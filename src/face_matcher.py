# -*- coding: utf-8 -*-
"""
Module nhận diện khuôn mặt - so sánh ảnh camera với ảnh chân dung
"""

import os
import hashlib
from dataclasses import dataclass
from datetime import date
import re
import shutil
import tempfile
import unicodedata
from typing import List, Dict, Optional, Tuple
import numpy as np

import sys
import pickle
import threading
import sqlite3
from datetime import datetime, date
from src.face_inference import FaceInferenceError, usable_face_representations
from src.scan_runtime import ScanCancelled, check_scan_cancelled, report_scan_activity
from src.identity_registry import is_numeric_employee_name

# Cấu hình an toàn console Windows tránh UnicodeEncodeError
if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

# Lazy loading để tránh import lỗi
_deepface = None
_deepface_lock = threading.Lock()

# Thư mục temp để lưu ảnh tạm (tránh lỗi đường dẫn tiếng Việt)
_temp_dir = None
_temp_dir_lock = threading.Lock()
_temp_copy_lock = threading.Lock()

# Bộ nhớ đệm vector khuôn mặt lưu trên ổ đĩa (.cache/)
_CACHE_LOCK = threading.Lock()
_DISK_CACHE = None
_CACHE_FILE = None
_CACHE_DB_FILE = None
_CACHE_DIRTY_COUNT = 0

def _get_cache_file():
    global _CACHE_FILE
    if _CACHE_FILE is None:
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        cache_dir = os.path.join(os.environ.get("ATTENDANCE_DATA_DIR") or base_dir, ".cache")
        os.makedirs(cache_dir, exist_ok=True)
        _CACHE_FILE = os.path.join(cache_dir, "face_embeddings.pkl")
    return _CACHE_FILE

def _get_cache_db_file():
    global _CACHE_DB_FILE, _CACHE_FILE
    if _CACHE_DB_FILE is not None:
        return _CACHE_DB_FILE
    if _CACHE_FILE is not None:
        return os.path.splitext(_CACHE_FILE)[0] + ".sqlite3"
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    cache_dir = os.path.join(os.environ.get("ATTENDANCE_DATA_DIR") or base_dir, ".cache")
    os.makedirs(cache_dir, exist_ok=True)
    return os.path.join(cache_dir, "face_embeddings.sqlite3")

def _get_sqlite_conn():
    db_file = _get_cache_db_file()
    conn = sqlite3.connect(db_file, timeout=30)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS face_embeddings (
            image_path TEXT NOT NULL,
            file_size INTEGER NOT NULL,
            mtime REAL NOT NULL,
            model_name TEXT NOT NULL,
            detector_backend TEXT NOT NULL,
            embedding BLOB NOT NULL,
            created_at TEXT NOT NULL,
            PRIMARY KEY (image_path, file_size, mtime, model_name, detector_backend)
        )
    """)
    conn.execute("CREATE INDEX IF NOT EXISTS idx_face_lookup ON face_embeddings(image_path, file_size, mtime)")
    return conn

def _migrate_pkl_cache_if_needed():
    cache_file = _get_cache_file()
    if os.path.exists(cache_file):
        try:
            with open(cache_file, 'rb') as f:
                loaded = pickle.load(f)
            if isinstance(loaded, dict) and loaded:
                now_str = datetime.now().isoformat()
                with _get_sqlite_conn() as conn:
                    rows = []
                    for key, emb in loaded.items():
                        if isinstance(key, tuple) and len(key) == 5:
                            img_p, sz, mt, mdl, dtc = key
                            blob = np.array(emb, dtype=np.float32).tobytes()
                            rows.append((str(img_p), int(sz), float(mt), str(mdl), str(dtc), blob, now_str))
                    if rows:
                        conn.executemany("""
                            INSERT OR REPLACE INTO face_embeddings 
                            (image_path, file_size, mtime, model_name, detector_backend, embedding, created_at)
                            VALUES (?, ?, ?, ?, ?, ?, ?)
                        """, rows)
                        conn.commit()
                print(f"[CACHE] Đã migrate thành công {len(rows)} vector từ {cache_file} sang SQLite")
            # Đổi tên sang .pkl.bak
            bak_file = cache_file + ".bak"
            try:
                if os.path.exists(bak_file):
                    os.remove(bak_file)
                os.rename(cache_file, bak_file)
            except Exception:
                pass
        except Exception as exc:
            print(f"[CACHE] Lỗi migrate pickle cache: {exc}")

def _load_disk_cache_locked():
    """Read once. Caller holds _CACHE_LOCK."""
    global _DISK_CACHE
    if _DISK_CACHE is None:
        _DISK_CACHE = {}
        # 1. Kiểm tra pickle test file (nếu _CACHE_FILE được chỉ định riêng cho test)
        cache_file = _get_cache_file()
        if os.path.exists(cache_file) and not cache_file.endswith('.sqlite3'):
            try:
                with open(cache_file, 'rb') as f:
                    loaded = pickle.load(f)
                if isinstance(loaded, dict):
                    _DISK_CACHE.update(loaded)
            except Exception as exc:
                print(f"[CACHE] Cannot read pickle cache; rebuilding: {exc}")

        # 2. Tự động migrate từ file .pkl cũ nếu có
        _migrate_pkl_cache_if_needed()

        # 3. Nạp từ SQLite
        try:
            with _get_sqlite_conn() as conn:
                cursor = conn.execute(
                    "SELECT image_path, file_size, mtime, model_name, detector_backend, embedding FROM face_embeddings"
                )
                count = 0
                for row in cursor:
                    key = (row[0], row[1], row[2], row[3], row[4])
                    emb = np.frombuffer(row[5], dtype=np.float32)
                    _DISK_CACHE[key] = emb
                    count += 1
                if count > 0:
                    print(f"[CACHE] Đã nạp {count} embeddings từ SQLite cache")
        except Exception as exc:
            print(f"[CACHE] Cannot read SQLite cache: {exc}")

    return _DISK_CACHE


def load_disk_cache():
    with _CACHE_LOCK:
        return _load_disk_cache_locked()


def _save_disk_cache_locked(force=False):
    """Lưu cache xuống SQLite và file dự phòng. Caller holds _CACHE_LOCK."""
    global _CACHE_DIRTY_COUNT
    if _DISK_CACHE is None or (_CACHE_DIRTY_COUNT == 0 and not force):
        return

    # 1. Lưu xuống SQLite
    try:
        now_str = datetime.now().isoformat()
        rows = []
        for key, emb in _DISK_CACHE.items():
            if isinstance(key, tuple) and len(key) == 5:
                img_p, sz, mt, mdl, dtc = key
                blob = np.array(emb, dtype=np.float32).tobytes()
                rows.append((str(img_p), int(sz), float(mt), str(mdl), str(dtc), blob, now_str))
        if rows:
            with _get_sqlite_conn() as conn:
                conn.executemany("""
                    INSERT OR REPLACE INTO face_embeddings 
                    (image_path, file_size, mtime, model_name, detector_backend, embedding, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, rows)
                conn.commit()
    except Exception as exc:
        print(f"[CACHE] Cannot save to SQLite: {exc}")

    # 2. Hỗ trợ ghi ra file pickle nếu _CACHE_FILE được chỉ định riêng (backward compatible)
    cache_file = _get_cache_file()
    if cache_file and not cache_file.endswith('.sqlite3'):
        temp_file = cache_file + ".tmp"
        try:
            with open(temp_file, "wb") as f:
                pickle.dump(_DISK_CACHE, f, protocol=pickle.HIGHEST_PROTOCOL)
                f.flush()
                os.fsync(f.fileno())
            os.replace(temp_file, cache_file)
            _CACHE_DIRTY_COUNT = 0
        except Exception as exc:
            print(f"[CACHE] Cannot save cache; changes remain pending: {exc}")
        finally:
            try:
                os.remove(temp_file)
            except OSError:
                pass
    else:
        _CACHE_DIRTY_COUNT = 0


def save_disk_cache(force=False):
    with _CACHE_LOCK:
        _save_disk_cache_locked(force=force)


def clear_face_cache() -> bool:
    """Xóa toàn bộ cache khuôn mặt cả trong RAM và trên SQLite"""
    global _DISK_CACHE, _CACHE_DIRTY_COUNT
    with _CACHE_LOCK:
        _DISK_CACHE = {}
        _CACHE_DIRTY_COUNT = 0
        try:
            with _get_sqlite_conn() as conn:
                conn.execute("DELETE FROM face_embeddings")
                conn.commit()
            cache_file = _get_cache_file()
            if os.path.exists(cache_file):
                os.remove(cache_file)
            print("[CACHE] Đã xóa toàn bộ bộ nhớ đệm khuôn mặt")
            return True
        except Exception as e:
            print(f"[CACHE] Lỗi xóa cache: {e}")
            return False


def get_temp_dir():
    """Lấy hoặc tạo thư mục temp (thread-safe)"""
    global _temp_dir
    if _temp_dir is None or not os.path.exists(_temp_dir):
        with _temp_dir_lock:
            if _temp_dir is None or not os.path.exists(_temp_dir):
                _temp_dir = tempfile.mkdtemp(prefix="face_matcher_")
    return _temp_dir

def copy_to_ascii_path(src_path: str) -> str:
    """
    Copy file sang thư mục temp với tên ASCII
    Giải quyết lỗi DeepFace không đọc được đường dẫn tiếng Việt
    """
    if not os.path.exists(src_path):
        print(f"  [copy_to_ascii] Source không tồn tại: {src_path}")
        return src_path
    
    try:
        ext = os.path.splitext(src_path)[1]
        abs_path = os.path.abspath(src_path)
        with open(src_path, 'rb') as source:
            content = source.read()
        ascii_name = f"img_{hashlib.sha256(content).hexdigest()}{ext}"
        
        temp_dir = get_temp_dir()
        dst_path = os.path.join(temp_dir, ascii_name)
        
        with _temp_copy_lock:
            if not os.path.exists(dst_path):
                # Publish an immutable snapshot atomically for concurrent scan threads.
                fd, staging = tempfile.mkstemp(dir=temp_dir, suffix=ext)
                try:
                    with os.fdopen(fd, 'wb') as output:
                        output.write(content)
                    os.replace(staging, dst_path)
                finally:
                    if os.path.exists(staging):
                        os.remove(staging)
        
        return dst_path
    except Exception as e:
        print(f"  [copy_to_ascii] Error: {e}")
        return src_path

def get_deepface():
    """Lazy load DeepFace để giảm thời gian khởi động (thread-safe)"""
    global _deepface
    if _deepface is None:
        with _deepface_lock:
            if _deepface is None:
                try:
                    from deepface import DeepFace
                    class ValidatedDeepFace:
                        @staticmethod
                        def represent(**request):
                            values = DeepFace.represent(**request)
                            return usable_face_representations(values, request['img_path'])
                    _deepface = ValidatedDeepFace
                except ImportError:
                    print("DeepFace chưa được cài đặt. Chạy: pip install deepface tf-keras")
                    return None
    return _deepface


def normalize_vietnamese(text: str) -> str:
    """
    Chuẩn hóa tên tiếng Việt - loại bỏ dấu và chuyển lowercase
    Ví dụ: "Lê Văn Tòng" -> "levantong"
    """
    if not text:
        return ""

    # Chuẩn hóa Unicode và loại bỏ dấu (combining marks)
    result = unicodedata.normalize('NFD', str(text))
    result = ''.join(c for c in result if unicodedata.category(c) != 'Mn')

    # Chuyển đ/Đ về d
    result = result.replace('đ', 'd').replace('Đ', 'd')

    # Lowercase + bỏ ký tự không phải chữ số
    result = result.lower()
    result = re.sub(r'[^a-z0-9]', '', result)
    return result


def calculate_name_similarity(name1: str, name2: str) -> float:
    """
    Tính độ tương đồng giữa 2 tên (0.0 - 1.0)
    Sử dụng thuật toán đơn giản dựa trên substring matching
    """
    n1 = normalize_vietnamese(name1)
    n2 = normalize_vietnamese(name2)
    
    if not n1 or not n2:
        return 0.0
    
    # Exact match
    if n1 == n2:
        return 1.0
    
    # Substring match
    if n1 in n2 or n2 in n1:
        shorter = min(len(n1), len(n2))
        longer = max(len(n1), len(n2))
        return shorter / longer
    
    # Prefix/suffix match
    common_prefix = 0
    for i in range(min(len(n1), len(n2))):
        if n1[i] == n2[i]:
            common_prefix += 1
        else:
            break
    
    return common_prefix / max(len(n1), len(n2))


@dataclass(frozen=True)
class MatchResult:
    status: str
    image_path: Optional[str]
    distance: Optional[float]
    project_id: str
    employee_id: Optional[str]
    reason: str = ""


class FaceMatcher:
    """So sánh khuôn mặt giữa ảnh camera và ảnh chân dung"""
    
    def __init__(
        self,
        portrait_dir: str,
        model_name: str = "ArcFace",
        detector_backend: str = "retinaface",
        distance_metric: str = "cosine",
        enforce_detection: bool = True,
        log_callback=None,
        identity_registry=None,
        inference_runner=None,
    ):
        """
        Args:
            portrait_dir: Thư mục chứa ảnh chân dung (Ảnh BV/)
            model_name: Model nhận diện (VGG-Face, Facenet, ArcFace, etc.)
            detector_backend: Backend detect mặt (retinaface/mtcnn/opencv)
            distance_metric: Metric so sánh (cosine/euclidean)
            enforce_detection: Bắt buộc detect mặt để tăng độ chính xác
            log_callback: Hàm callback để gửi log (optional)
        """
        self.identity_registry = identity_registry
        self.portrait_dir = portrait_dir
        self.model_name = model_name
        self.detector_backend = detector_backend
        self.distance_metric = distance_metric
        self.enforce_detection = enforce_detection
        self.portrait_cache = {}  # {person_name: [portrait_paths]}
        self.project_portrait_cache = {}  # {project_name: {person_name: [portrait_paths]}}
        self._embedding_cache = {}  # {path: (mtime, embedding)}
        self._photo_embedding_cache = {}
        self.log_callback = log_callback
        self.inference_runner = inference_runner
        self.checkpoints = getattr(inference_runner, "checkpoints", None)
        self._scan_portraits()

    def _log(self, message: str, log_type: str = "default"):
        """Gửi log qua callback hoặc print"""
        if self.log_callback:
            self.log_callback(message, log_type)
        print(message)  # Always print to console too
    
    def _scan_portraits(self):
        """Quét thư mục chân dung và cache đường dẫn, hỗ trợ cấu trúc 1 cấp hoặc 2 cấp (theo dự án)"""
        self.portrait_cache = {}
        self.project_portrait_cache = {}
        if not os.path.exists(self.portrait_dir):
            print(f"Thư mục ảnh chân dung không tồn tại: {self.portrait_dir}")
            return
        
        supported_ext = {'.jpg', '.jpeg', '.png', '.bmp'}

        def _add_person_images(p_name: str, paths: List[str], proj_name: Optional[str] = None):
            if not paths or is_numeric_employee_name(p_name):
                return
            self.portrait_cache.setdefault(p_name, []).extend(paths)
            if proj_name:
                self.project_portrait_cache.setdefault(proj_name, {}).setdefault(p_name, []).extend(paths)
        
        for item in os.listdir(self.portrait_dir):
            item_path = os.path.join(self.portrait_dir, item)
            
            if os.path.isdir(item_path):
                sub_items = os.listdir(item_path)
                sub_dirs = [s for s in sub_items if os.path.isdir(os.path.join(item_path, s))]
                img_files = [os.path.join(item_path, s) for s in sub_items if os.path.splitext(s)[1].lower() in supported_ext]
                
                if sub_dirs:
                    # Thư mục Dự Án (chứa các thư mục con là từng nhân viên)
                    project_name = item
                    for s_dir in sub_dirs:
                        person_path = os.path.join(item_path, s_dir)
                        p_images = [
                            os.path.join(person_path, f)
                            for f in os.listdir(person_path)
                            if os.path.splitext(f)[1].lower() in supported_ext
                        ]
                        _add_person_images(s_dir, p_images, project_name)
                    if img_files:
                        for img in img_files:
                            p_name = os.path.splitext(os.path.basename(img))[0]
                            _add_person_images(p_name, [img], project_name)
                else:
                    # Thư mục Nhân Viên trực tiếp
                    _add_person_images(item, img_files)
            else:
                ext = os.path.splitext(item)[1].lower()
                if ext in supported_ext:
                    person_name = os.path.splitext(item)[0]
                    _add_person_images(person_name, [item_path])
        
        print(f"Đã load {len(self.portrait_cache)} người từ thư mục chân dung ({len(self.project_portrait_cache)} dự án)")

    def reload_portraits(self):
        """Tải lại danh sách ảnh chân dung (dùng khi thêm/sửa/xóa/chuyển dự án)"""
        self._scan_portraits()
    
    def find_portrait(self, person_name: str, project_name: Optional[str] = None) -> Optional[str]:
        """Tìm ảnh chân dung đầu tiên cho một người (backward compatible)"""
        portraits = self.find_portraits(person_name, project_name=project_name)
        return portraits[0] if portraits else None
    
    def find_portraits(self, person_name: str, project_name: Optional[str] = None) -> List[str]:
        """Exact project-local lookup for display only, never an identity decision."""
        if not project_name:
            return []
        return list(self.project_portrait_cache.get(project_name, {}).get(person_name, []))

    def _get_detected_embeddings(self, image_path: str) -> List[np.ndarray]:
        """Cache all detected faces by exact image bytes and detection settings.

        FaceNotDetected means no face; other exceptions remain errors.
        A fresh ASCII snapshot also avoids the legacy mtime-based copy cache.
        """
        check_scan_cancelled()
        if self.detector_backend.lower() == "skip":
            raise ValueError("Face detection cannot be skipped")
        with open(image_path, "rb") as image_file:
            content = image_file.read()
        if self.checkpoints is not None:
            return self.checkpoints.get(
                image_path, content, self.model_name, self.detector_backend,
                lambda: self._infer_snapshot(image_path, content))
        key = (hashlib.sha256(content).hexdigest(), self.model_name,
               self.detector_backend, True, 'face-quality-v2')
        if key not in self._photo_embedding_cache:
            self._photo_embedding_cache[key] = self._infer_snapshot(image_path, content)
        return self._photo_embedding_cache[key]

    def _infer_snapshot(self, image_path, content):
        deepface = self.inference_runner or get_deepface()
        if deepface is None:
            raise RuntimeError("DeepFace is unavailable")
        with tempfile.TemporaryDirectory(prefix="face_photo_") as folder:
            snapshot = os.path.join(folder, "image" + os.path.splitext(image_path)[1])
            with open(snapshot, "wb") as image_file:
                image_file.write(content)
            try:
                representations = deepface.represent(
                    img_path=snapshot, model_name=self.model_name,
                    detector_backend=self.detector_backend, enforce_detection=True,
                    **({"cache_result": False} if self.checkpoints is not None else {}))
            except Exception as exc:
                # Detection already loads this module; avoid importing heavy DeepFace here.
                exceptions = sys.modules.get("deepface.modules.exceptions")
                no_face = getattr(exceptions, "FaceNotDetected", None)
                if no_face is None or not isinstance(exc, no_face):
                    raise
                representations = []
        if not isinstance(representations, list):
            raise ValueError("Invalid face detection response")
        embeddings = []
        for representation in representations:
            vector = np.asarray(representation["embedding"], dtype=np.float32)
            if (vector.ndim != 1 or not vector.size or
                    not np.all(np.isfinite(vector)) or np.linalg.norm(vector) == 0):
                raise ValueError("Invalid detected face embedding")
            embeddings.append(vector)
        return embeddings

    def match_employee_in_photo(
        self, *, project_id: str, employee_id: str, attendance_date: date,
        image_path: str, distance_threshold: Optional[float] = None
    ) -> MatchResult:
        """Compare every detected camera face with confirmed single-face portraits."""
        threshold = (self._get_default_threshold() if distance_threshold is None
                     else distance_threshold)
        if not np.isfinite(threshold) or threshold <= 0:
            raise ValueError("Invalid matching threshold: must be finite and positive")

        def result(status, distance=None, reason=""):
            return MatchResult(status, str(image_path) if status == "matched" else None,
                               distance, project_id, employee_id, reason)

        try:
            registry = self.identity_registry
            if not registry or not registry.is_member(project_id, employee_id, attendance_date):
                return result("identity_unresolved", reason="Chưa xác nhận nhân viên trong đúng dự án/ngày")
            portraits = registry.portrait_paths(project_id, employee_id, attendance_date)
            if not portraits:
                return result("no_portrait", reason="Chưa có chân dung nhân viên đã xác nhận")
            references = []
            for path in portraits:
                report_scan_activity('Đang đọc chân dung', image=os.path.basename(path), image_index=1, image_total=len(portraits))
                faces = self._get_detected_embeddings(str(path))
                if len(faces) == 1:
                    references.append(faces[0])
            if not references:
                return result("no_portrait", reason="Chân dung cần có một khuôn mặt đọc được")
            report_scan_activity('Đang đối chiếu ảnh', image=os.path.basename(image_path), image_index=1, image_total=1)
            faces = self._get_detected_embeddings(str(image_path))
            if not faces:
                return result("no_face", reason="Không phát hiện khuôn mặt trong ảnh")
            distances = [self._cosine_distance(face, reference)
                         if self.distance_metric == "cosine"
                         else float(np.linalg.norm(face - reference))
                         for face in faces for reference in references]
            if not all(np.isfinite(value) for value in distances):
                raise ValueError("Invalid face comparison distance")
            best_distance = min(distances)
            if best_distance <= threshold:
                return result("matched", best_distance,
                              "Có khuôn mặt khớp chân dung trong ngưỡng so sánh")
            return result("no_match", best_distance,
                          "Không có khuôn mặt đạt ngưỡng so sánh")
        except (ScanCancelled, FaceInferenceError):
            raise
        except Exception as exc:
            return result("error", reason=f"Lỗi đối chiếu khuôn mặt: {exc}")

    def match_employee_in_images(
        self, *, project_id: str, employee_id: str, attendance_date: date,
        camera_images: List[str], distance_threshold: Optional[float] = None,
        fast_mode: bool = True, log_detail: bool = False
    ) -> MatchResult:
        registry = self.identity_registry
        if not registry or not registry.is_member(project_id, employee_id, attendance_date):
            return MatchResult("identity_unresolved", None, None, project_id, employee_id,
                               "Chưa xác nhận nhân viên trong đúng dự án/ngày hiệu lực")
        # Supplemental group photos use all faces, including during downstream attendance analysis.
        from src.supplement_evidence import evidence_is_visible
        from pathlib import Path
        import json
        supplemental_results, legacy_images = [], []
        for path in camera_images:
            check_scan_cancelled()
            image = Path(path)
            try:
                metadata = json.loads(image.with_suffix(image.suffix + '.json').read_text(encoding='utf-8'))
            except (OSError, ValueError):
                metadata = {}
            if not evidence_is_visible(image):
                continue
            if isinstance(metadata, dict) and metadata.get('source') == 'supplement_original':
                result = self.match_employee_in_photo(project_id=project_id,
                    employee_id=employee_id, attendance_date=attendance_date, image_path=str(image),
                    distance_threshold=distance_threshold)
                if fast_mode and result.status == 'matched':
                    return result
                supplemental_results.append(result)
            else:
                legacy_images.append(str(image))
        matched = [result for result in supplemental_results if result.status == 'matched']
        if matched:
            return min(matched, key=lambda result:result.distance)
        if not legacy_images:
            if supplemental_results:
                return min(supplemental_results, key=lambda result:float('inf') if result.distance is None else result.distance)
            return MatchResult("no_match", None, None, project_id, employee_id,
                               "Không có ảnh đã hoàn tất để đối chiếu")
        camera_images = legacy_images
        portraits = registry.portrait_paths(project_id, employee_id, attendance_date)
        if not portraits:
            return MatchResult("no_portrait", None, None, project_id, employee_id,
                               "Chưa có chân dung đã xác nhận")
        embeddings = []
        for index, path in enumerate(portraits, 1):
            report_scan_activity('Đang đọc chân dung', image=os.path.basename(path), image_index=index, image_total=len(portraits))
            embeddings.append(self._get_embedding(str(path)))
        embeddings = [value for value in embeddings if value is not None]
        if not embeddings:
            return MatchResult("error", None, None, project_id, employee_id,
                               "Không đọc được khuôn mặt từ chân dung")
        threshold = self._get_default_threshold() if distance_threshold is None else distance_threshold
        if not np.isfinite(threshold) or threshold <= 0:
            raise ValueError("Ngưỡng so sánh không hợp lệ")
        best_path, best_distance, compared = None, float("inf"), 0
        for index, path in enumerate(camera_images, 1):
            report_scan_activity('Đang đối chiếu ảnh', image=os.path.basename(path), image_index=index, image_total=len(camera_images))
            vector = self._get_embedding(str(path))
            if vector is None:
                continue
            distances = [self._cosine_distance(vector, ref) if self.distance_metric == "cosine"
                         else float(np.linalg.norm(vector-ref)) for ref in embeddings]
            distance = min(distances)
            if not np.isfinite(distance):
                continue
            compared += 1
            if distance < best_distance:
                best_path, best_distance = str(path), distance
            if fast_mode and best_distance <= threshold:
                break
        if not compared:
            return MatchResult("error", None, None, project_id, employee_id,
                               "Không đọc được khuôn mặt từ ảnh camera")
        if best_distance <= threshold:
            return MatchResult("matched", best_path, best_distance, project_id, employee_id)
        return MatchResult("no_match", None, best_distance, project_id, employee_id,
                           "Không có khuôn mặt đạt ngưỡng so sánh")

    def _cosine_distance(self, a: np.ndarray, b: np.ndarray) -> float:
        denom = (np.linalg.norm(a) * np.linalg.norm(b)) + 1e-12
        return float(1.0 - np.dot(a, b) / denom)

    def _get_embedding(self, image_path: str) -> Optional[np.ndarray]:
        check_scan_cancelled()
        if not image_path or not os.path.exists(image_path):
            return None

        try:
            if self.detector_backend.lower() == 'skip':
                return None
            if self.checkpoints is not None:
                faces = self._get_detected_embeddings(image_path)
                return faces[0] if len(faces) == 1 else None
            stat = os.stat(image_path)
            with open(image_path, 'rb') as source:
                content_hash = hashlib.sha256(source.read()).hexdigest()
            cache_key = (
                os.path.abspath(image_path),
                stat.st_size,
                stat.st_mtime,
                self.model_name,
                f'{self.detector_backend}|face-quality-v2|{content_hash}'
            )

            # 1. Kiểm tra cache chung
            global _DISK_CACHE, _CACHE_DIRTY_COUNT
            with _CACHE_LOCK:
                if _DISK_CACHE is None:
                    _load_disk_cache_locked()
                if cache_key in _DISK_CACHE:
                    return _DISK_CACHE[cache_key]

            # 2. Tính toán vector với DeepFace
            DeepFace = self.inference_runner or get_deepface()
            if DeepFace is None:
                return None

            img_ascii = copy_to_ascii_path(image_path)
            reps = DeepFace.represent(
                img_path=img_ascii,
                model_name=self.model_name,
                detector_backend=self.detector_backend,
                enforce_detection=True
            )
            if not reps or len(reps) != 1:
                return None

            embedding = np.array(reps[0]["embedding"], dtype=np.float32)
            if (embedding.ndim != 1 or not embedding.size or
                    not np.all(np.isfinite(embedding)) or np.linalg.norm(embedding) == 0):
                return None

            # 3. Ghi vào cache chung
            with _CACHE_LOCK:
                if cache_key in _DISK_CACHE:
                    return _DISK_CACHE[cache_key]
                if _DISK_CACHE is not None:
                    _DISK_CACHE[cache_key] = embedding
                    _CACHE_DIRTY_COUNT += 1
                    if _CACHE_DIRTY_COUNT >= 20:
                        _save_disk_cache_locked()

            return embedding
        except ScanCancelled:
            raise
        except FaceInferenceError as exc:
            raise FaceInferenceError(f'{os.path.basename(image_path)}: {exc}') from exc
        except Exception:
            return None

    def save_cache(self):
        """Lưu toàn bộ cache xuống đĩa"""
        if self.checkpoints is None:
            save_disk_cache(force=True)

    def _get_default_threshold(self) -> float:
        if self.distance_metric == "cosine":
            model = self.model_name.lower()
            if model == "arcface":
                return 0.37
            if model == "facenet512":
                return 0.38
            if model == "vgg-face":
                return 0.45
        return 0.40

    def match_face_in_images(self, person_name, camera_images, **kwargs):
        """Legacy name-only calls cannot establish an employee identity."""
        self._log("Cần mã nhân viên và dự án đã xác nhận; không tự ghép theo tên.", "warning")
        return None

    def match_all_faces(self, person_name, camera_images, max_matches=1):
        self._log("Cần mã nhân viên và dự án đã xác nhận; không tự ghép theo tên.", "warning")
        return []


def simple_face_match(portrait_path: str, camera_images: List[str]) -> Optional[str]:
    """
    So sánh đơn giản - trả về ảnh camera đầu tiên match với portrait
    """
    DeepFace = get_deepface()
    if DeepFace is None:
        return None
    
    for camera_img in camera_images:
        try:
            portrait_ascii = copy_to_ascii_path(portrait_path)
            camera_ascii = copy_to_ascii_path(camera_img)
            result = DeepFace.verify(
                img1_path=portrait_ascii,
                img2_path=camera_ascii,
                model_name="ArcFace",
                detector_backend="retinaface",
                enforce_detection=True
            )
            
            if result.get('verified', False):
                return camera_img
                
        except Exception:
            continue
    
    return None


# Test
if __name__ == '__main__':
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    
    portrait_dir = r'd:\Projects\phan mem quet mat\Ảnh BV'
    matcher = FaceMatcher(portrait_dir)
    
    print("\n=== Test FaceMatcher ===")
    print(f"Số người trong cache: {len(matcher.portrait_cache)}")
    
    # Test tìm portrait
    test_name = "Nguyen Van A"
    portrait = matcher.find_portrait(test_name)
    print(f"Portrait cho {test_name}: {portrait}")




