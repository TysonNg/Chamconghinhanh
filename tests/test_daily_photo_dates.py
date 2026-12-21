import io
from pathlib import Path
import pytest
from PIL import Image
from flask import Flask

def make_client(tmp_path):
    from src.daily_photo_routes import register_daily_photo_routes
    app = Flask(__name__)
    app.testing = True
    register_daily_photo_routes(app, lambda: tmp_path)
    return app.test_client()

def photo():
    f = io.BytesIO()
    Image.new("RGB",(12,12), "navy").save(f,"PNG")
    f.seek(0)
    return f

def test_upload_view_delete_are_scoped_to_full_date(tmp_path):
    c = make_client(tmp_path)
    for day in ("2026-08-01","2026-09-01"):
        r = c.post("/api/photos/daily/upload", data={"project":"Site","date":day,"files":(photo(),"same.png")})
        assert r.status_code == 200
    r = c.get("/api/photos/daily/2026-09-01?project=Site")
    assert len(r.json["photos"]) == 1
    assert c.get(r.json["photos"][0]["url"]).status_code == 200
    stats = c.get("/api/photos/daily?project=Site&period=2026-09").json
    assert len(stats["days"]) == 30
    assert stats["days"][0]["image_count"] == 1
    assert c.post("/api/photos/daily/delete",json={"project":"Site","date":"2026-09-01","delete_all":True}).status_code == 200
    assert (tmp_path/"Site"/"2026-08-01"/"same.png").exists()
    assert not (tmp_path/"Site"/"2026-09-01"/"same.png").exists()

@pytest.mark.parametrize("day", ["01","2026-02-30","2026-9-1","../../outside"])
def test_incomplete_or_invalid_date_never_writes(tmp_path, day):
    c = make_client(tmp_path)
    r = c.post("/api/photos/daily/upload",data={"project":"Site","date":day,"files":(photo(),"photo.png")})
    assert r.status_code == 400
    assert not list(tmp_path.rglob("photo.png"))

def test_legacy_mapping_requires_safety_confirmation_but_not_reviewer_name(tmp_path):
    c = make_client(tmp_path)
    old=tmp_path/"Site"/"01"
    old.mkdir(parents=True)
    (old/"original.png").write_bytes(photo().getvalue())
    assert c.get("/api/photos/daily/2026-09-01?project=Site").status_code == 409
    r=c.post("/api/photos/daily/legacy-map",json={"project":"Site","folder":"01","date":"2026-09-01"})
    assert r.status_code == 400
    r=c.post("/api/photos/daily/legacy-map",json={"project":"Site","folder":"01","date":"2026-09-01","confirm_single_period":True})
    assert r.status_code == 200
    assert r.json["mapping"]["confirmed_by"] == "system"
    assert len(c.get("/api/photos/daily/2026-09-01?project=Site").json["photos"]) == 1
    assert len(c.get("/api/photos/daily/2026-08-01?project=Site").json["photos"]) == 0

def test_upload_does_not_overwrite_existing_photo(tmp_path):
    c=make_client(tmp_path)
    for _ in range(2):
        assert c.post("/api/photos/daily/upload",data={"project":"Site","date":"2026-09-01","files":(photo(),"same.png")}).status_code == 200
    assert len(list((tmp_path/"Site"/"2026-09-01").glob("*.png"))) == 2

def test_invalid_project_and_filename_cannot_escape(tmp_path):
    c=make_client(tmp_path)
    assert c.post("/api/photos/daily/upload",data={"project":"..","date":"2026-09-01","files":(photo(),"a.png")}).status_code == 400
    assert c.post("/api/photos/daily/delete",json={"project":"Site","date":"2026-09-01","filename":"../outside"}).status_code == 400

def test_delete_all_days_scoped_to_period(tmp_path):
    c = make_client(tmp_path)
    # Upload to August and September
    c.post("/api/photos/daily/upload", data={"project":"Site","date":"2026-08-15","files":(photo(),"aug.png")})
    c.post("/api/photos/daily/upload", data={"project":"Site","date":"2026-09-01","files":(photo(),"sep1.png")})
    c.post("/api/photos/daily/upload", data={"project":"Site","date":"2026-09-02","files":(photo(),"sep2.png")})

    # Delete all days in September 2026
    r = c.post("/api/photos/daily/delete", json={"project":"Site", "period":"2026-09", "delete_all_days":True, "scope":"period"})
    assert r.status_code == 200
    assert r.json["deleted_count"] == 2

    # Verify September photos are gone and August remains
    assert not (tmp_path / "Site" / "2026-09-01" / "sep1.png").exists()
    assert not (tmp_path / "Site" / "2026-09-02" / "sep2.png").exists()
    assert (tmp_path / "Site" / "2026-08-15" / "aug.png").exists()

def test_delete_all_days_entire_project(tmp_path):
    c = make_client(tmp_path)
    c.post("/api/photos/daily/upload", data={"project":"Site","date":"2026-08-15","files":(photo(),"aug.png")})
    c.post("/api/photos/daily/upload", data={"project":"Site","date":"2026-09-01","files":(photo(),"sep1.png")})

    r = c.post("/api/photos/daily/delete", json={"project":"Site", "delete_all_days":True, "scope":"all"})
    assert r.status_code == 200
    assert r.json["deleted_count"] == 2
    assert not (tmp_path / "Site" / "2026-08-15" / "aug.png").exists()
    assert not (tmp_path / "Site" / "2026-09-01" / "sep1.png").exists()



def test_listing_exposes_shift_without_losing_legacy_or_bad_metadata(tmp_path):
    import json
    c = make_client(tmp_path)
    folder = tmp_path / "Site" / "2026-10-01"
    folder.mkdir(parents=True)
    for name in ("morning.png", "afternoon.png", "legacy.png", "broken.png"):
        (folder / name).write_bytes(photo().getvalue())
    for shift, time in (("morning", "05:00:00"), ("afternoon", "16:00:00")):
        (folder / (shift + ".png.json")).write_text(json.dumps({"shift": shift, "send_time": time}), encoding="utf-8")
    (folder / "broken.png.json").write_text("broken", encoding="utf-8")
    response = c.get("/api/photos/daily/2026-10-01?project=Site")
    assert response.status_code == 200
    photos = {p["filename"]: p for p in response.json["photos"]}
    assert len(photos) == 4
    assert photos["morning.png"]["shift"] == "morning"
    assert photos["afternoon.png"]["send_time"] == "16:00:00"
    assert photos["legacy.png"]["shift"] == "unknown"
    assert photos["broken.png"]["shift"] == "unknown"


def test_gallery_thumbnail_reuses_decoding_and_checks_visibility(tmp_path, monkeypatch):
    client = make_client(tmp_path)
    folder = tmp_path / "Site" / "2026-09-01"
    folder.mkdir(parents=True)
    path = folder / "sample.png"
    Image.new("RGB", (1440, 720), "red").save(path)
    info = client.get("/api/photos/daily/2026-09-01?project=Site").json["photos"][0]
    url = info["thumbnail_url"]
    with client.get(info["url"]) as original:
        assert original.data == path.read_bytes()
    with client.get(url) as response:
        assert response.mimetype == "image/jpeg"
        assert Image.open(io.BytesIO(response.data)).size == (360, 180)
        tag = response.headers["ETag"]
        first = response.data
    with monkeypatch.context() as patch:
        def unexpected(*args, **kwargs):
            pytest.fail("cached view must not rescan the day or decode again")
        patch.setattr(Path, "iterdir", unexpected)
        patch.setattr(Image, "open", unexpected)
        assert client.get(url, headers={"If-None-Match": tag}).status_code == 304
        with client.get(info["url"]) as original:
            assert original.status_code == 200

    Image.new("RGB", (800, 800), "blue").save(path)
    assert client.get(url).data != first
    metadata = path.with_suffix(".png.json")
    metadata.write_text('{"source":"supplement_original"}')
    for link in (url, info["url"]):
        assert client.get(link).status_code == 404
    path.unlink()
    assert client.get(url).status_code == 404


def test_calendar_only_recounts_changed_days(tmp_path, monkeypatch):
    client = make_client(tmp_path)
    url = "/api/photos/daily?project=Site&period=2026-09"
    for day in ("01", "02"):
        folder = tmp_path / "Site" / ("2026-09-" + day)
        folder.mkdir(parents=True)
        (folder / "a.png").write_bytes(photo().getvalue())
    def counts():
        return [d["image_count"] for d in client.get(url).json["days"][:2]]

    assert counts() == [1, 1]
    visited = []
    original = Path.iterdir
    def tracked(path):
        if path.parent.name == "Site":
            visited.append(path.name)
        return original(path)
    monkeypatch.setattr(Path, "iterdir", tracked)
    assert counts() == [1, 1]
    assert not visited
    client.post("/api/photos/daily/upload", data={
        "project": "Site", "date": "2026-09-02", "files": (photo(), "b.png")})
    assert counts() == [1, 2]
    assert visited == ["2026-09-02"]
    client.post("/api/photos/daily/delete", json={
        "project": "Site", "date": "2026-09-02", "filename": "b.png"})
    assert counts() == [1, 1]
    meta = folder / "a.png.json"
    meta.write_text('{}')
    assert counts() == [1, 1]
    meta.write_text('{"source":"supplement_original"}')
    assert counts() == [1, 0]
    assert client.get(url.replace("Site", "Other")).json["days"][0]["image_count"] == 0
