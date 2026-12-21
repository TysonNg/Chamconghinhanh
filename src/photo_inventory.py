"""Shared, bounded camera counts. Listings and file reads always check visibility live."""
import re
from collections import Counter
from functools import lru_cache

IMAGE_EXTENSIONS = frozenset({".jpg", ".jpeg", ".png", ".bmp", ".webp", ".gif"})


def visible_image(p):
    from src.supplement_evidence import evidence_is_visible
    return (p.suffix.lower() in IMAGE_EXTENSIONS and not p.is_symlink()
            and p.is_file() and evidence_is_visible(p))


def images(folder):
    if not folder.is_dir() or folder.is_symlink():
        return []
    return sorted(p for p in folder.iterdir() if visible_image(p))


@lru_cache(maxsize=512)
def _day_inventory(folder, version):
    # Rebuild only for days where files were added, removed or renamed.
    counts = Counter()
    dynamic = []
    sidecars = []
    entries = set(folder.iterdir())
    for path in entries:
        if path.suffix.lower() not in IMAGE_EXTENSIONS:
            continue
        metadata = path.with_suffix(path.suffix + ".json")
        if re.fullmatch(r"[a-f0-9]{12}", path.stem):
            # Supplement visibility also depends on live SQLite state.
            dynamic.append(path)
        elif metadata in entries:
            sidecars.append((path, metadata))
        elif visible_image(path):
            counts[path.suffix.lower()] += 1
    return counts, dynamic, sidecars


@lru_cache(maxsize=4096)
def _metadata_visible(path, version):
    return visible_image(path)


def image_count(folder, extensions=IMAGE_EXTENSIONS):
    try:
        info = folder.stat()
        version = (info.st_ino, info.st_mtime_ns)
        counts, dynamic, sidecars = _day_inventory(folder, version)
        count = sum(counts[ext] for ext in extensions)
        count += sum(visible_image(p) for p in dynamic if p.suffix.lower() in extensions)
        for path, metadata in sidecars:
            if path.suffix.lower() not in extensions:
                continue
            # Editing existing Zalo metadata need not touch the directory.
            stat = metadata.stat()
            count += _metadata_visible(path, (version, stat.st_mtime_ns, stat.st_size))
        return count
    except FileNotFoundError:
        return sum(p.suffix.lower() in extensions for p in images(folder))
