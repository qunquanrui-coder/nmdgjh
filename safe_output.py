"""Helpers for writing results without replacing existing user files."""

from contextlib import contextmanager
from pathlib import Path, PureWindowsPath
import errno
import os
import shutil
import tempfile


def _validate_target_path(path: Path) -> Path:
    p = Path(path)
    if p.name and PureWindowsPath(p.name).is_reserved():
        raise ValueError(f"非法系统保留文件名: {p.name}")
    if p.parent and not p.parent.exists():
        p.parent.mkdir(parents=True, exist_ok=True)
    return p


def new_output_directory(path: Path) -> Path:
    """Create a separate directory for each export without touching previous ones."""
    path = _validate_target_path(path)
    index = 0
    while True:
        candidate = path if index == 0 else path.with_name(f"{path.name} ({index})")
        try:
            candidate.mkdir()
            return candidate
        except FileExistsError:
            index += 1


@contextmanager
def new_output_file(path: Path):
    """Exclusively create a unique filename and remove incomplete output on error."""
    path = _validate_target_path(path)
    index = 0
    while True:
        candidate = path if index == 0 else path.with_name(f"{path.stem} ({index}){path.suffix}")
        try:
            stream = candidate.open("xb")
            break
        except FileExistsError:
            index += 1
    try:
        with stream:
            yield stream, candidate
    except BaseException:
        try:
            candidate.unlink()
        except OSError:
            pass
        raise


def publish_output(tmp_path: Path, desired_path: Path) -> Path:
    """Publish a complete result exclusively, preserving existing files and the temp."""
    tmp_path = Path(tmp_path)
    desired_path = _validate_target_path(desired_path)
    index = 0
    fallback_exc = None
    while True:
        candidate = desired_path if index == 0 else desired_path.with_name(
            f"{desired_path.stem} ({index}){desired_path.suffix}"
        )
        try:
            # A hard link publishes the fully written file atomically and fails
            # rather than replacing a file created by another process.
            os.link(tmp_path, candidate)
            return candidate
        except FileExistsError:
            index += 1
        except OSError as exc:
            # Filesystems without hard-link support use exclusive copying.
            if exc.errno not in (errno.EPERM, errno.EACCES, errno.EXDEV, errno.ENOTSUP, errno.EOPNOTSUPP, errno.EINVAL):
                raise
            fallback_exc = exc
            break

    # Cross-volume (EXDEV): stage into destination directory first, then hard-link atomically.
    if fallback_exc is not None and fallback_exc.errno == errno.EXDEV:
        staged_tmp = None
        try:
            fd, staged_name = tempfile.mkstemp(prefix=".pub_", suffix=desired_path.suffix, dir=str(desired_path.parent))
            staged_tmp = Path(staged_name)
            with os.fdopen(fd, "wb") as dst, tmp_path.open("rb") as src:
                shutil.copyfileobj(src, dst)
            idx2 = index
            while True:
                candidate = desired_path if idx2 == 0 else desired_path.with_name(
                    f"{desired_path.stem} ({idx2}){desired_path.suffix}"
                )
                try:
                    os.link(staged_tmp, candidate)
                    return candidate
                except FileExistsError:
                    idx2 += 1
                except OSError:
                    break
        finally:
            if staged_tmp is not None:
                try:
                    staged_tmp.unlink(missing_ok=True)
                except OSError:
                    pass

    with new_output_file(desired_path) as (output, actual_path):
        with tmp_path.open("rb") as source:
            shutil.copyfileobj(source, output)
    return actual_path
