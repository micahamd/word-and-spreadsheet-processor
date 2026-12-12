"""Stage writes beside the destination so a failed conversion leaves it intact."""

import os
from pathlib import Path
import shutil
import tempfile


def file_stamp(path):
    if not path:
        return None
    try:
        stat = Path(path).stat()
    except FileNotFoundError:
        return None
    return stat.st_mtime_ns, stat.st_size, stat.st_ino


def save_atomic(path, writer, protected):
    """Keep one original per Office destination per editing session."""
    target = Path(path).resolve()
    initial = file_stamp(target)
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=target.suffix, delete=False) as f:
        staged = Path(f.name)
    try:
        office = target.suffix.lower() in {".docx", ".xlsx"}
        if writer(str(staged)) is False or (office and not staged.stat().st_size):
            raise OSError(f"Could not serialize {target.name}")
        if office and target.exists() and target not in protected:
            with tempfile.NamedTemporaryFile(
                prefix=target.stem + ".original-", suffix=target.suffix,
                dir=target.parent, delete=False
            ) as backup:
                with target.open("rb") as src:
                    shutil.copyfileobj(src, backup)
        if file_stamp(target) != initial:
            raise OSError("Destination changed during save. Save your edits to another file.")
        os.replace(staged, target)
        protected.add(target)
    finally:
        staged.unlink(missing_ok=True)
