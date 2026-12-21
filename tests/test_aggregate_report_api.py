import src.app as app_module
from src.app import ExcelFaceTask, PDFFaceTask, _build_report_options


def test_build_report_options_uses_employee_files_instead_of_ui_range():
    assert _build_report_options(
        {
            "report_project_name": "Chung cư Tân Thuận Đông",
            "from_date": "2026-07-01",
            "to_date": "2026-07-31",
        },
        "Dự Án EHome3",
    ) == {
        "project_name": "Dự Án EHome3",
    }


def test_build_report_options_ignores_stale_or_invalid_ui_dates():
    assert _build_report_options(
        {"from_date": "invalid", "to_date": "also-invalid"},
        "Dự án",
    ) == {"project_name": "Dự án"}


def test_report_options_snapshot_saved_employee_order_and_leave():
    order, paused = ['b', 'a'], ['b']
    options = _build_report_options({}, 'Dự án', order, paused)
    order.reverse()
    paused.clear()
    assert options == {'project_name': 'Dự án', 'employee_order': ['b', 'a'], 'paused_employee_ids': ['b']}


def test_face_task_status_exposes_aggregate_report():
    for task_class in (ExcelFaceTask, PDFFaceTask):
        task = task_class("task-1")
        task.aggregate_report = {"name": "GIAI_TRINH.docx", "folder": "dot-1"}
        assert task.to_dict()["aggregate_report"] == {
            "name": "GIAI_TRINH.docx",
            "folder": "dot-1",
        }


def test_aggregate_reports_api_lists_excel_and_pdf_reports(tmp_path, monkeypatch):
    excel_dir = tmp_path / "excel"
    pdf_dir = tmp_path / "pdf"
    (excel_dir / "dot-thang-7").mkdir(parents=True)
    (pdf_dir / "bao-cao-pdf").mkdir(parents=True)

    excel_report = excel_dir / "dot-thang-7" / "GIAI_TRINH_DU_AN_A_01-07-2026_31-07-2026.docx"
    pdf_report = pdf_dir / "bao-cao-pdf" / "GIAI_TRINH_DU_AN_B_01-07-2026_31-07-2026.docx"
    excel_report.write_bytes(b"excel-report")
    pdf_report.write_bytes(b"pdf-report")
    (excel_dir / "dot-thang-7" / "NGUYEN_VAN_A.docx").write_bytes(b"personal-report")

    monkeypatch.setattr(app_module, "EXCEL_FACE_OUTPUT_DIR", str(excel_dir))
    monkeypatch.setattr(app_module, "PDF_FACE_OUTPUT_DIR", str(pdf_dir))

    response = app_module.app.test_client().get("/api/aggregate-reports")

    assert response.status_code == 200
    payload = response.get_json()
    assert payload["count"] == 2
    assert {(item["source"], item["folder"], item["name"]) for item in payload["files"]} == {
        ("Excel", "dot-thang-7", excel_report.name),
        ("PDF", "bao-cao-pdf", pdf_report.name),
    }
    assert all(item["download_url"].startswith("/api/") for item in payload["files"])


def test_delete_aggregate_report_removes_only_selected_source_file(tmp_path, monkeypatch):
    filename = "GIAI_TRINH_BAO_CAO.docx"
    for source in ("excel", "pdf"):
        root = tmp_path / source
        folder = root / "dot-cham-cong"
        folder.mkdir(parents=True)
        (folder / filename).write_bytes(b"report")
        (folder / "NHAN_VIEN.docx").write_bytes(b"personal")
        monkeypatch.setattr(app_module, f"{source.upper()}_FACE_OUTPUT_DIR", str(root))

    client = app_module.app.test_client()
    url = "/api/aggregate-reports/delete"
    report = {"source": "PDF", "folder": "dot-cham-cong", "filename": filename}
    assert client.post(url, json={**report, "filename": "NHAN_VIEN.docx"}).status_code == 400
    assert client.post(url, json={**report, "folder": "../excel"}).status_code == 400
    assert client.post(url, json={**report, "source": "Other"}).status_code == 400
    assert client.post(url, json=report).get_json()["success"]
    assert client.post(url, json=report).status_code == 404
    assert (tmp_path / "pdf" / "dot-cham-cong" / "NHAN_VIEN.docx").is_file()
    remaining = client.get("/api/aggregate-reports").get_json()["files"]
    assert [(file["source"], file["name"]) for file in remaining] == [("Excel", filename)]


def test_supplement_routes_have_been_removed():
    assert not any(rule.rule.startswith("/api/supplement/") for rule in app_module.app.url_map.iter_rules())
