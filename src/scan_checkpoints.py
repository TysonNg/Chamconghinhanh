"""Persistent inference checkpoints. Never store an attendance decision here."""
from collections import OrderedDict
import hashlib
import logging
import os
from pathlib import Path
import sqlite3
import threading

import numpy as np

from src.scan_runtime import check_scan_cancelled

log = logging.getLogger(__name__)
QUALITY = "face-quality-v2"


def validate(matrix):
    if (matrix.ndim != 2 or (len(matrix) and (not matrix.shape[1]
            or not np.isfinite(matrix).all() or np.any(np.linalg.norm(matrix, axis=1) == 0)))):
        raise ValueError("Invalid detected face embedding")
    matrix.setflags(write=False)
    return matrix


class ScanCheckpoints:
    """Share immutable detections across workers, renames, retries and restarts."""

    def __init__(self, base_dir):
        self.path = Path(base_dir) / ".cache" / "face_embeddings.sqlite3"
        self._db = None
        self._lock = threading.RLock()
        self._pending = {}
        self._recent = OrderedDict()
        self._generation = 0
        self.hits = self.computed = 0
        self.error = False

    def _connect(self):
        if self._db is None:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            db = sqlite3.connect(self.path, timeout=3, check_same_thread=False)
            try:
                db.execute("PRAGMA journal_mode=WAL")
                db.execute("""CREATE TABLE IF NOT EXISTS scan_faces (
                    digest TEXT, model TEXT, detector TEXT, quality TEXT,
                    faces INTEGER NOT NULL, vectors BLOB NOT NULL,
                    PRIMARY KEY (digest, model, detector, quality))""")
                self._legacy = bool(db.execute(
                    "SELECT 1 FROM sqlite_master WHERE type='table' AND name='face_embeddings'"
                ).fetchone())
            except Exception:
                db.close()
                raise
            self._db = db
        return self._db

    def _read(self, key, path, size):
        db = self._connect()
        row = db.execute("""SELECT faces, vectors FROM scan_faces
            WHERE digest=? AND model=? AND detector=? AND quality=?""", key).fetchone()
        if row is None and self._legacy:
            digest, model, detector, quality = key
            row = db.execute("""SELECT 1, embedding FROM face_embeddings WHERE
                image_path=? AND file_size=? AND mtime=? AND model_name=? AND detector_backend=?""",
                (os.path.abspath(path), size, os.stat(path).st_mtime, model,
                 f"{detector}|{quality}|{digest}")).fetchone()
        if row is None:
            return None
        count, data = row
        if count == 0 and not data:
            return np.empty((0, 0), dtype=np.float32)
        if count <= 0:
            raise ValueError("Invalid face count")
        return validate(np.frombuffer(data, dtype=np.float32).reshape(count, -1))

    def _remember(self, key, matrix):
        self._recent[key] = matrix
        if len(self._recent) > 1024:
            self._recent.popitem(last=False)

    def get(self, path, content, model, detector, infer):
        key = (hashlib.sha256(content).hexdigest(), model, detector, QUALITY)
        while True:
            check_scan_cancelled()
            with self._lock:
                if key in self._recent:
                    self.hits += 1
                    self._recent.move_to_end(key)
                    return list(self._recent[key])
                event = self._pending.get(key)
                if event is None:
                    try:
                        matrix = self._read(key, path, len(content))
                    except (ValueError, sqlite3.Error, OSError):
                        self.error = True
                        log.warning("Cannot read scan checkpoint", exc_info=True)
                        matrix = None
                    if matrix is not None:
                        self.hits += 1
                        self._remember(key, matrix)
                        return list(matrix)
                    event = self._pending[key] = threading.Event()
                    generation = self._generation
                    break
            event.wait(.1)

        try:
            # No lock held while running the native model. Failures are retryable.
            faces = infer()
            matrix = validate(np.stack(faces).astype(np.float32) if faces
                              else np.empty((0, 0), dtype=np.float32))
            with self._lock:
                if generation == self._generation:
                    self.computed += 1
                    self._remember(key, matrix)
                    try:
                        with self._connect() as db:
                            db.execute("INSERT OR REPLACE INTO scan_faces VALUES (?,?,?,?,?,?)",
                                       (*key, len(matrix), matrix.tobytes()))
                    except (sqlite3.Error, OSError):
                        self.error = True
                        log.warning("Cannot save scan checkpoint", exc_info=True)
            return list(matrix)
        finally:
            with self._lock:
                self._pending.pop(key).set()

    def status(self):
        with self._lock:
            return dict(reused=self.hits, computed=self.computed, storage_error=self.error)

    def clear(self):
        with self._lock:
            self._generation += 1
            self._recent.clear()
            self.hits = self.computed = 0
            with self._connect() as db:
                db.execute("DELETE FROM scan_faces")
                if self._legacy:
                    db.execute("DELETE FROM face_embeddings")
            self.error = False

    def close(self):
        with self._lock:
            if self._db is not None:
                self._db.close()
                self._db = None
