"""Compatibility for supplementary photos saved by earlier versions."""
import hashlib
import json
import os
import re
import shutil
import sqlite3
import threading
from functools import wraps
from datetime import datetime, timezone
from pathlib import Path

_LOCKS = {}
_LOCKS_GUARD = threading.Lock()
_EVIDENCE_DBS = {}
_LOCK_DEPTH = threading.local()


def serialized(method):
    """Serialize publication/deletion/recovery across threads and app processes."""
    @wraps(method)
    def run(self, *args, **kwargs):
        key = str(self.db_path.resolve())
        with _LOCKS_GUARD:
            lock = _LOCKS.setdefault(key, threading.RLock())
        with lock:
            active = getattr(_LOCK_DEPTH, "active", set())
            if key in active:
                return method(self, *args, **kwargs)
            with (self.data_dir / ".supplement-write.lock").open("a+b") as handle:
                handle.seek(0, 2)
                if handle.tell() == 0:
                    handle.write(b"0")
                    handle.flush()
                handle.seek(0)
                try:
                    if os.name == "nt":
                        import msvcrt
                        msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
                    else:
                        import fcntl
                        fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                except OSError as exc:
                    raise RuntimeError("Đang có thao tác ảnh khác; hãy thử lại") from exc
                try:
                    _LOCK_DEPTH.active = active | {key}
                    return method(self, *args, **kwargs)
                finally:
                    _LOCK_DEPTH.active = active
                    handle.seek(0)
                    if os.name == "nt":
                        msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
                    else:
                        fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
    return run

class EvidenceConnection(sqlite3.Connection):
    """Commit/rollback and close deterministically (SQLite locks persist on Windows)."""
    def __exit__(self, *args):
        try:
            return super().__exit__(*args)
        finally:
            self.close()


def now():
    return datetime.now(timezone.utc).isoformat()


def registered_supplement(path):
    """Identify our retained records even when their metadata is missing/broken."""
    path = Path(path).resolve()
    if not re.fullmatch(r'[a-f0-9]{12}', path.stem):
        return False
    databases = [db for root,db in list(_EVIDENCE_DBS.items()) if path.is_relative_to(root)]
    for db in databases:
        try:
            with sqlite3.connect(Path(db).as_uri() + '?mode=ro', uri=True, factory=EvidenceConnection) as c:
                if c.execute('SELECT 1 FROM staging_photos WHERE id=?',(path.stem,)).fetchone():
                    return True
        except sqlite3.Error:
            return True
    return False


def evidence_is_visible(path):
    """Readers must not consume files from an uncommitted apply operation."""
    path = Path(path)
    sidecar = path.with_suffix(path.suffix + '.json')
    if not sidecar.exists():
        return not registered_supplement(path)
    try:
        meta = json.loads(sidecar.read_text(encoding='utf-8'))
        if not isinstance(meta, dict):
            return not registered_supplement(path)
        operation_id = meta.get('operation_id')
        if not operation_id:
            return meta.get('source') != 'supplement_original' and not registered_supplement(path)
        input_root = next((p for p in path.parents if p.name == 'input_images'), None)
        db = Path(meta['operation_db']).resolve()
        if input_root is None or not db.is_relative_to(input_root.parent.resolve()) or not db.is_file():
            return False
        with sqlite3.connect(db.as_uri() + '?mode=ro', uri=True, factory=EvidenceConnection) as c:
            row = c.execute('SELECT state FROM supplement_operations WHERE id=?', (operation_id,)).fetchone()
        return bool(row and row[0] == 'committed' and meta.get('sha256') == hashlib.sha256(path.read_bytes()).hexdigest())
    except (OSError, ValueError, KeyError, sqlite3.Error, TypeError):
        return not registered_supplement(path) and not bool(locals().get('operation_id'))


class LegacySupplementEvidence:
    def __init__(self, data_dir, input_images_dir):
        self.data_dir = data_dir
        self.input_images_dir = input_images_dir
        self.temp_dir = data_dir / 'supplement_temp'
        self.db_path = data_dir / 'supplement_batches.sqlite3'
        if self.db_path.is_file():
            _EVIDENCE_DBS[input_images_dir.resolve()] = self.db_path.resolve()
            self._recover_if_initialized()

    def _connect(self):
        connection = sqlite3.connect(self.db_path, timeout=30, factory=EvidenceConnection)
        connection.row_factory = sqlite3.Row
        return connection

    @serialized
    def _recover_if_initialized(self):
        with self._connect() as connection:
            initialized = connection.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='supplement_operations'"
            ).fetchone()
        if initialized:
            self._recover_operations()

    def _audit(self, c, record_id, action, details):
        c.execute('INSERT INTO supplement_history(record_id,action,at,details) VALUES(?,?,?,?)',
                  (record_id, action, now(), json.dumps(details, ensure_ascii=False)))

    def mutate_attendance(self, action):
        if self.db_path.is_file():
            return self._mutate_with_legacy_lock(action)
        return action()

    @serialized
    def _mutate_with_legacy_lock(self, action):
        return action()

    def _remove_owned_files(self, doc, root):
        for entry in doc.get('files',[]):
            path=Path(entry['dest'])
            if not path.resolve().is_relative_to(root.resolve()) or path.is_symlink():
                raise RuntimeError('Đường dẫn phục hồi không hợp lệ')
            if path.exists() and 'inode' in entry:
                stat=path.stat()
                if (stat.st_dev,stat.st_ino)==(entry['device'],entry['inode']):
                    path.unlink()

    def _owned_cleanup(self, document):
        # Older journals cannot establish image ownership: preserve evidence for repair.
        for entry in document.get('files', []):
            dest = Path(entry['dest'])
            sidecar = dest.with_suffix(dest.suffix + '.json')
            if dest.exists() and 'inode' not in entry and sidecar.exists():
                metadata = json.loads(sidecar.read_text(encoding='utf-8'))
                if metadata.get('operation_id') == document['id']:
                    raise RuntimeError('Unresolved recovery: missing file ownership evidence in older journal')
        for entry in document.get('files', []):
            dest = Path(entry['dest'])
            if not dest.resolve().is_relative_to(self.input_images_dir.resolve()):
                raise RuntimeError('Không thể phục hồi đường dẫn ngoài thư mục ảnh')
            sidecar = dest.with_suffix(dest.suffix + '.json')
            # Match the staged file identity. A sidecar does not prove ownership of the image.
            if dest.exists() and 'inode' in entry:
                stat=dest.stat()
                if (stat.st_dev,stat.st_ino)==(entry['device'],entry['inode']):
                    dest.unlink()
            if sidecar.exists():
                metadata=json.loads(sidecar.read_text(encoding='utf-8'))
                if metadata.get('operation_id')==document['id']:
                    sidecar.unlink()

    def _recover_operations(self):
        with self._connect() as c:
            c.execute('BEGIN IMMEDIATE')
            for row in c.execute("SELECT * FROM supplement_operations WHERE state='prepared'").fetchall():
                doc = json.loads(row['document'])
                if doc.get('kind') == 'create':
                    self._remove_owned_files(doc,self.data_dir)
                    c.execute('DELETE FROM staging_photos WHERE intake_operation_id=?',(row['id'],))
                elif doc.get('kind') == 'delete':
                    for entry in doc['files']:
                        source, trash = Path(entry['source']), Path(entry['trash'])
                        if not source.resolve().is_relative_to(self.data_dir.resolve()) or not trash.resolve().is_relative_to(self.temp_dir.resolve()):
                            raise RuntimeError('Đường dẫn phục hồi xóa không hợp lệ')
                        if trash.exists():
                            if 'inode' in entry and (trash.stat().st_dev,trash.stat().st_ino)!=(entry['device'],entry['inode']):
                                raise RuntimeError('File phục hồi không thuộc thao tác xóa')
                            if source.exists():
                                raise RuntimeError('Nguồn đã tồn tại; không ghi đè khi phục hồi')
                            os.replace(trash, source)
                else:
                    self._owned_cleanup(doc)
                c.execute("UPDATE supplement_operations SET state='rolled_back' WHERE id=?", (row['id'],))
                self._audit(c, '', 'recovered', {'operation_id':row['id']})
                stage=self.temp_dir/row['id']
                if stage.resolve().is_relative_to(self.temp_dir.resolve()):
                    shutil.rmtree(stage,ignore_errors=True)

        with self._connect() as c:
            for row in c.execute("SELECT * FROM supplement_operations WHERE state='committed'").fetchall():
                doc=json.loads(row['document'])
                if doc.get('kind')=='delete':
                    for entry in doc['files']:
                        trash=Path(entry['trash'])
                        if not trash.resolve().is_relative_to(self.temp_dir.resolve()) or trash.is_symlink():
                            raise RuntimeError('Đường dẫn dọn dẹp không hợp lệ')
                        if trash.exists() and 'inode' in entry and (trash.stat().st_dev,trash.stat().st_ino)==(entry['device'],entry['inode']):
                            try:
                                trash.unlink()
                            except OSError:
                                pass  # Retry next recovery; original deletion is already committed.
                stage=self.temp_dir/row['id']
                if stage.resolve().is_relative_to(self.temp_dir.resolve()):
                    shutil.rmtree(stage,ignore_errors=True)
