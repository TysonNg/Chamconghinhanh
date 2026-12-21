"""Exercise the real matcher and SQLite across restarts with deterministic AI."""
import os
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import time

import numpy as np
import pytest

from src.face_inference import FaceInferenceRunner, FaceInferenceError, GIB
from src.face_matcher import FaceMatcher
from src.scan_runtime import ScanCancelled


def make_matcher(root, infer):
    runner = FaceInferenceRunner(base_dir=root)
    runner.represent = infer
    return FaceMatcher(str(root / "portraits"), inference_runner=runner)


def test_resume_and_incremental_by_exact_bytes(tmp_path):
    calls = []
    def infer(**kwargs):
        content = Path(kwargs["img_path"]).read_bytes()
        calls.append(content)
        if content == b"stop" and calls.count(content) == 1:
            raise ScanCancelled()
        if content == b"none":
            return []
        values = [[1., 0.], [0., 1.]] if content == b"pair" else [[1., 0.]]
        return [{"embedding": v} for v in values]

    paths = [tmp_path / f"{i}.jpg" for i in range(4)]
    for p, data in zip(paths, [b"face", b"none", b"pair", b"stop"]):
        p.write_bytes(data)
    matcher = make_matcher(tmp_path, infer)
    try:
        with pytest.raises(ScanCancelled):
            for path in paths:
                matcher._get_embedding(str(path))
        assert matcher.checkpoints.computed == 3
    finally:
        matcher.inference_runner.close()

    matcher = make_matcher(tmp_path, infer)
    try:
        results = [matcher._get_embedding(str(p)) for p in paths]
        assert calls == [b"face", b"none", b"pair", b"stop", b"stop"]
        assert results[1:3] == [None, None]
        assert len(matcher._get_detected_embeddings(str(paths[2]))) == 2
        stat = paths[0].stat()
        paths[0].write_bytes(b"edit")
        os.utime(paths[0], ns=(stat.st_atime_ns, stat.st_mtime_ns))
        for p in paths:
            matcher._get_embedding(str(p))
        assert calls[5:] == [b"edit"]
        matcher.model_name = "Other"
        matcher._get_embedding(str(paths[0]))
        matcher.detector_backend = "opencv"
        matcher._get_embedding(str(paths[0]))
        assert len(calls) == 8
        matcher.checkpoints.clear()
        matcher._get_embedding(str(paths[0]))
        assert len(calls) == 9
    finally:
        matcher.inference_runner.close()


def test_concurrent_duplicate_photos_and_retry_after_failure(tmp_path):
    calls = []
    def infer(**kwargs):
        calls.append(1)
        if len(calls) == 1:
            raise FaceInferenceError("timeout")
        time.sleep(.05)
        return [{"embedding": [1., 0.]}]
    matcher = make_matcher(tmp_path, infer)
    paths = [tmp_path / f"{i}.png" for i in range(6)]
    for path in paths:
        path.write_bytes(b"same")
    try:
        with pytest.raises(FaceInferenceError):
            matcher._get_embedding(str(paths[0]))
        with ThreadPoolExecutor(max_workers=6) as pool:
            vectors = list(pool.map(matcher._get_embedding, map(str, paths)))
        assert all(np.array_equal(v, [1., 0.]) for v in vectors)
        assert len(calls) == 2
        assert matcher.checkpoints.status() == dict(computed=1, reused=5, storage_error=False)
    finally:
        matcher.inference_runner.close()


def test_reduced_worker_budget_on_low_memory():
    hardware = dict(cpu_count=4, total_ram=8*GIB, available_ram=6*GIB)
    runner = FaceInferenceRunner(hardware_provider=lambda: hardware)
    try:
        assert runner.report_workers() == 3
        assert runner.status()["threads_per_worker"] == 1
        hardware["available_ram"] = GIB
        assert runner.report_workers() == 1
    finally:
        runner.close()


def test_legacy_vector_requires_original_bytes_and_clear_removes_it(tmp_path):
    import hashlib
    import sqlite3
    image = tmp_path / "original.jpg"
    image.write_bytes(b"existing")
    matcher = make_matcher(tmp_path, lambda **kw: pytest.fail("unexpected inference"))
    store = matcher.checkpoints
    store.path.parent.mkdir()
    db = sqlite3.connect(store.path)
    try:
        db.execute("""CREATE TABLE face_embeddings (
            image_path TEXT, file_size INTEGER, mtime REAL, model_name TEXT,
            detector_backend TEXT, embedding BLOB)""")
        digest = hashlib.sha256(image.read_bytes()).hexdigest()
        db.execute("INSERT INTO face_embeddings VALUES (?,?,?,?,?,?)", (
            str(image), image.stat().st_size, image.stat().st_mtime, matcher.model_name,
            matcher.detector_backend + "|face-quality-v2|" + digest,
            np.array([1, 0], dtype=np.float32).tobytes()))
        db.commit()
        assert matcher._get_embedding(str(image)).tolist() == [1, 0]
        assert store.hits == 1
        store.clear()
        assert db.execute("SELECT count(*) FROM face_embeddings").fetchone()[0] == 0
    finally:
        db.close()
        matcher.inference_runner.close()
