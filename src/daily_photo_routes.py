"""Daily photo endpoints with strict calendar and project boundaries."""
import calendar
import io
import json
import os
import re
import threading
import time
import uuid
from functools import lru_cache
from datetime import date, datetime, timezone
from pathlib import Path
from urllib.parse import urlencode
from flask import Blueprint, jsonify, request, send_file
from PIL import Image, ImageOps
from src.attendance_dates import canonical_day_path, parse_attendance_date, resolve_day_folder
from src.photo_inventory import IMAGE_EXTENSIONS, image_count, images, visible_image

_manifest_lock = threading.Lock()

def safe_component(value):
    if not isinstance(value, str) or not value.strip() or value.strip() in (".", "..") or re.search(r'[<>:"/\\|?*\x00-\x1f]', value):
        raise ValueError("Tên dự án hoặc tệp không hợp lệ")
    return value.strip()

def register_daily_photo_routes(app, input_root, project_resolver=None, evidence_service_provider=None):
    bp = Blueprint("daily_photos", __name__)
    word_exports = {}
    word_exports_lock = threading.Lock()

    # Keep previews in RAM only. Limit concurrent decodes of large camera files.
    decoders = threading.BoundedSemaphore(2)

    @lru_cache(maxsize=512)
    def preview(path, version):
        with decoders, Image.open(path) as image:
            if image.width * image.height > 40_000_000:
                raise ValueError("Ảnh vượt quá 40 megapixel")
            image.thumbnail((360, 360), Image.Resampling.LANCZOS)
            output = io.BytesIO()
            ImageOps.exif_transpose(image).convert("RGB").save(output, "JPEG", quality=82)
            return output.getvalue()

    def evidence_write_guard(action):
        from functools import wraps
        @wraps(action)
        def guarded(*args,**kwargs):
            service=evidence_service_provider() if evidence_service_provider else None
            if service:
                return service.mutate_attendance(lambda:action(*args,**kwargs))
            return action(*args,**kwargs)
        return guarded

    @bp.errorhandler(ValueError)
    def invalid(exc):
        return jsonify(success=False, error=str(exc)), 400

    @bp.errorhandler(RuntimeError)
    def conflict(exc):
        return jsonify(success=False, error=str(exc)), 409

    def project_path(values):
        reference = values.get("project_id") or values.get("project", "")
        if project_resolver:
            selected = project_resolver(reference)
            if not selected["active"]:
                raise ValueError("Dự án đã được lưu trữ")
            project = selected["storage_dir"]
        else:
            project = safe_component(reference)
        root = Path(input_root()).resolve()
        path = root / project
        if not path.resolve().is_relative_to(root):
            raise ValueError("Đường dẫn dự án không hợp lệ")
        return project, path

    def requested_day(values, fallback=None):
        value = values.get("date") or fallback or values.get("day")
        day = parse_attendance_date(value)
        if str(value).strip() != day.isoformat():
            raise ValueError("API yêu cầu ngày YYYY-MM-DD")
        return day

    def folder_for(values, day, write=False):
        project, root = project_path(values)
        result = resolve_day_folder(root, day)
        if result.status not in ("found", "missing"):
            raise RuntimeError(result.reason)
        # Never split a mapped legacy day's data across two directories.
        folder = result.path if result.path else canonical_day_path(root, day)
        if write:
            folder.mkdir(parents=True, exist_ok=True)
        return project, folder

    @bp.get("/api/photos/daily")
    def stats():
        project, root = project_path(request.args)
        period = request.args.get("period", "")
        if not re.fullmatch(r"\d{4}-\d{2}", period):
            raise ValueError("Chọn tháng/năm theo định dạng YYYY-MM")
        first = parse_attendance_date(period + "-01")
        days = []
        for d in range(1, calendar.monthrange(first.year, first.month)[1] + 1):
            day = date(first.year, first.month, d)
            result = resolve_day_folder(root, day)
            count = image_count(result.path) if result.path else 0
            days.append({"day": f"{d:02}", "date": day.isoformat(), "image_count": count,
                         "has_images": bool(count), "status": result.status, "reason": result.reason})
        legacy = [p.name for p in root.iterdir() if p.is_dir() and re.fullmatch(r"\d{1,2}", p.name)] if root.exists() else []
        return jsonify(success=True, project=project, period=period, days=days, legacy_folders=sorted(legacy))

    def shift_info(photo):
        try:
            metadata = json.loads(Path(str(photo) + ".json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {"shift": "unknown", "send_time": None}
        if not isinstance(metadata, dict):
            return {"shift": "unknown", "send_time": None}
        shift = metadata.get("shift", "unknown")
        return {"shift": shift if shift in ("morning", "afternoon", "outside", "unknown") else "unknown",
                "send_time": metadata.get("send_time")}

    @bp.get("/api/photos/daily/<day>")
    def listing(day):
        target = requested_day(request.args, day)
        project, folder = folder_for(request.args, target)
        photos = []
        for p in images(folder):
            url = "/api/photos/view/daily?" + urlencode(
                {"project": project, "date": target.isoformat(), "filename": p.name})
            photos.append({**shift_info(p), "filename": p.name, "size_kb": round(p.stat().st_size / 1024, 1),
                           "url": url, "thumbnail_url": url + "&thumbnail=1"})
        return jsonify(success=True, project=project, date=target.isoformat(), day=f"{target.day:02}",
                       photos=photos, total=len(photos))

    @bp.get("/api/photos/daily/export-word")
    def export_word():
        from src.daily_photo_word_exporter import export_daily_photo_word
        target = requested_day(request.args)
        project, folder = folder_for(request.args, target)
        photos = [{"path": p, **shift_info(p)} for p in images(folder)]
        if not photos:
            raise ValueError("Ngày đang chọn không có ảnh để xuất Word")
        display_name = project
        if project_resolver:
            selected = project_resolver(request.args.get("project_id") or request.args.get("project", ""))
            display_name = selected["display_name"]
        try:
            output, filename = export_daily_photo_word(display_name, target, photos)
        except ValueError:
            raise
        except Exception:
            app.logger.exception("Daily photo Word export failed")
            return jsonify(success=False, error="Không thể tạo file Word. Vui lòng thử lại."), 500
        return send_file(output, as_attachment=True, download_name=filename,
                         mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                         max_age=0)

    @bp.get("/api/photos/daily/export-month-word")
    def export_month_word():
        from src.daily_photo_word_exporter import export_monthly_photo_word
        project, root = project_path(request.args)
        period = request.args.get("period", "")
        if not re.fullmatch(r"\d{4}-\d{2}", period):
            raise ValueError("Chọn tháng/năm theo định dạng YYYY-MM")
        first = parse_attendance_date(period + "-01")
        days = []
        for number in range(1, calendar.monthrange(first.year, first.month)[1] + 1):
            day = date(first.year, first.month, number)
            result = resolve_day_folder(root, day)
            if result.status not in ("found", "missing"):
                raise RuntimeError(f'{day.strftime("%d/%m/%Y")}: {result.reason}')
            photos = [{"path": p, **shift_info(p)} for p in images(result.path)] if result.path else []
            days.append((day, photos))
        if not any(photos for _, photos in days):
            raise ValueError("Tháng đang chọn không có ảnh để xuất Word")
        display_name = project
        if project_resolver:
            selected = project_resolver(request.args.get("project_id") or request.args.get("project", ""))
            display_name = selected["display_name"]
        export_id = request.args.get('export_id')
        if export_id and not re.fullmatch(r'[a-zA-Z0-9_-]{1,80}', export_id):
            raise ValueError('Mã xuất Word không hợp lệ')
        def progress(done, total, status=None, error=None):
            if not export_id:
                return
            with word_exports_lock:
                word_exports[export_id] = dict(project=project, period=period, completed_days=done,
                    total_days=total, status=status or ('saving' if done == total else 'running'),
                    error=error, updated=time.monotonic())
        if export_id:
            with word_exports_lock:
                now = time.monotonic()
                for old_id, item in list(word_exports.items()):
                    if now - item['updated'] > 3600:
                        del word_exports[old_id]
                if export_id in word_exports:
                    raise ValueError('Lượt xuất này đã được gửi. Vui lòng chờ hoặc thử lại.')
                if len(word_exports) >= 64:
                    raise ValueError('Có nhiều lượt xuất Word. Vui lòng thử lại sau.')
                word_exports[export_id] = dict(project=project, period=period, completed_days=0,
                    total_days=len(days), status='running', error=None, updated=now)
        try:
            output, filename = export_monthly_photo_word(display_name, period, days, progress_callback=progress)
            progress(len(days), len(days), 'completed')
        except ValueError as exc:
            progress(0, len(days), 'failed', str(exc))
            raise
        except Exception:
            progress(0, len(days), 'failed', 'Không thể tạo file Word. Vui lòng thử lại.')
            app.logger.exception("Monthly daily-Word ZIP export failed")
            return jsonify(success=False, error="Không thể tạo file Word. Vui lòng thử lại."), 500
        return send_file(output, as_attachment=True, download_name=filename,
                         mimetype="application/zip",
                         max_age=0)

    @bp.get('/api/photos/daily/export-progress')
    def export_progress():
        project, _ = project_path(request.args)
        with word_exports_lock:
            item = word_exports.get(request.args.get('export_id'))
            if not item or item['project'] != project:
                return jsonify(success=False, error='Chưa có trạng thái xuất Word'), 404
            snapshot = {key: value for key, value in item.items() if key not in ('project', 'updated')}
        return jsonify(success=True, **snapshot)

    @bp.get("/api/photos/view/daily")
    def view():
        name = safe_component(request.args.get("filename"))
        _, folder = folder_for(request.args, requested_day(request.args))
        p = folder / name
        if (folder.is_symlink() or not folder.resolve().is_relative_to(folder.parent.resolve())
                or not visible_image(p)):
            return jsonify(error="Không tìm thấy ảnh"), 404
        if request.args.get("thumbnail") == "1":
            try:
                info = p.stat()
                version = (info.st_ino, info.st_size, info.st_mtime_ns, info.st_ctime_ns)
                data = preview(p, version)
            except (OSError, ValueError, Image.DecompressionBombError):
                # Keep formats readable by the browser available for viewing.
                return send_file(p)
            response = app.response_class(data, mimetype="image/jpeg")
            response.cache_control.private = True
            response.cache_control.no_cache = True
            response.add_etag()
            return response.make_conditional(request)
        return send_file(p)

    @bp.post("/api/photos/daily/upload")
    @evidence_write_guard
    def upload():
        target = requested_day(request.form)
        project, root = project_path(request.form)
        files = request.files.getlist("files") or request.files.getlist("photos")
        if not files:
            raise ValueError("Không có ảnh")
        prepared = []
        for file in files:
            name = safe_component(file.filename)
            if Path(name).suffix.lower() not in IMAGE_EXTENSIONS:
                raise ValueError("Định dạng ảnh không hỗ trợ")
            raw = file.read(20 * 1024 * 1024 + 1)
            if len(raw) > 20 * 1024 * 1024:
                raise ValueError("Ảnh tối đa 20MB")
            try:
                with Image.open(io.BytesIO(raw)) as image:
                    if image.width * image.height > 40000000:
                        raise ValueError("Ảnh vượt quá 40 megapixel")
                    image.verify()
            except OSError as exc:
                raise ValueError("Tệp ảnh không hợp lệ") from exc
            prepared.append((name, raw))
        # New writes always use the ISO folder; a legacy mapping must be migrated first.
        resolution = resolve_day_folder(root, target)
        if resolution.status not in ("missing", "found"):
            raise RuntimeError(resolution.reason)
        destination = canonical_day_path(root, target)
        if resolution.path and resolution.path != destination:
            raise RuntimeError("Chuyển thư mục cũ sang YYYY-MM-DD trước khi tải thêm ảnh")
        destination.mkdir(parents=True, exist_ok=True)
        saved = []
        for name, raw in prepared:
            p = destination / name
            while True:
                try:
                    with p.open("xb") as f:
                        f.write(raw)
                    break
                except FileExistsError:
                    p = destination / f"{Path(name).stem}_{uuid.uuid4().hex[:12]}{Path(name).suffix}"
            saved.append(p.name)
        return jsonify(success=True, project=project, date=target.isoformat(), saved_count=len(saved), files=saved)

    @bp.post("/api/photos/daily/delete")
    @evidence_write_guard
    def delete():
        data = request.get_json()
        if not isinstance(data, dict):
            raise ValueError("Yêu cầu phải là JSON object")

        if data.get("delete_all_days") is True or (data.get("delete_all") is True and not data.get("date") and not data.get("day") and not data.get("filename")):
            project, root = project_path(data)
            if not root.exists():
                return jsonify(success=True, deleted_count=0, message="Không tìm thấy thư mục dự án")

            period = data.get("period")
            scope = str(data.get("scope", "period" if period else "all")).strip().lower()
            target_folders = set()

            if scope == "all" or not period or period == "all":
                for sub in root.iterdir():
                    if sub.is_dir() and not sub.is_symlink():
                        if (re.fullmatch(r"\d{4}-\d{2}-\d{2}", sub.name) or
                            re.fullmatch(r"\d{2}-\d{2}-\d{4}", sub.name) or
                            re.fullmatch(r"\d{1,2}", sub.name)):
                            target_folders.add(sub)
            else:
                if not re.fullmatch(r"\d{4}-\d{2}", period):
                    raise ValueError("Chọn tháng/năm theo định dạng YYYY-MM")
                first = parse_attendance_date(period + "-01")
                num_days = calendar.monthrange(first.year, first.month)[1]
                for d in range(1, num_days + 1):
                    day_obj = date(first.year, first.month, d)
                    resolution = resolve_day_folder(root, day_obj)
                    if resolution.path and resolution.path.is_dir():
                        target_folders.add(resolution.path)
                    canon = canonical_day_path(root, day_obj)
                    if canon.is_dir():
                        target_folders.add(canon)
                for sub in root.iterdir():
                    if sub.is_dir() and not sub.is_symlink() and sub.name.startswith(f"{period}-"):
                        target_folders.add(sub)

            total_deleted = 0
            for folder in target_folders:
                selected = images(folder)
                for p in selected:
                    p.unlink()
                    p.with_suffix(p.suffix + ".json").unlink(missing_ok=True)
                    total_deleted += 1
                if re.fullmatch(r"\d{4}-\d{2}-\d{2}", folder.name):
                    try:
                        folder.rmdir()
                    except OSError:
                        pass

            return jsonify(
                success=True,
                project=project,
                deleted_count=total_deleted,
                message=f"Đã xóa {total_deleted} ảnh của các ngày"
            )

        name = safe_component(data["filename"]) if data.get("filename") else None
        _, folder = folder_for(data, requested_day(data))
        if data.get("delete_all") is not True and not name:
            raise ValueError("Chọn ảnh cần xóa")
        selected = images(folder) if data.get("delete_all") is True else [p for p in images(folder) if p.name == name]
        for p in selected:
            p.unlink()
            p.with_suffix(p.suffix + ".json").unlink(missing_ok=True)
        return jsonify(success=True, deleted_count=len(selected), message=f"Đã xóa {len(selected)} ảnh")

    @bp.post("/api/photos/daily/legacy-map")
    @evidence_write_guard
    def legacy_map():
        data = request.get_json()
        if not isinstance(data, dict):
            raise ValueError("Yêu cầu phải là JSON object")
        _, root = project_path(data)
        folder = data.get("folder", "")
        day = requested_day(data)
        reviewer = str(data.get("reviewer") or "system").strip()
        if not re.fullmatch(r"\d{1,2}", folder) or int(folder) != day.day:
            raise ValueError("Thư mục DD phải khớp ngày")
        if not (root / folder).is_dir() or (root / folder).is_symlink():
            raise ValueError("Không tìm thấy thư mục cũ")
        if data.get("confirm_single_period") is not True:
            raise ValueError("Cần xác nhận mọi ảnh thuộc cùng ngày")
        path = root / "attendance-period.json"
        with _manifest_lock:
            payload = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {"version": 1, "mappings": {}}
            previous = payload["mappings"].get(folder)
            if previous and previous.get("date") != day.isoformat():
                raise RuntimeError("Thư mục đã được gán ngày khác; kiểm tra dữ liệu trước khi thay đổi")
            if previous and previous.get("migrated_to"):
                raise ValueError("Thư mục đã chuyển đổi; không ghi đè lịch sử mapping")
            payload["mappings"][folder] = {"date": day.isoformat(), "confirmed_by": reviewer,
                                           "confirmed_at": datetime.now(timezone.utc).isoformat()}
            temp = path.with_suffix(".json.tmp")
            temp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            os.replace(temp, path)
        return jsonify(success=True, mapping=payload["mappings"][folder])

    app.register_blueprint(bp)
