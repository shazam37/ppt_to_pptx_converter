"""Filesystem locations used by ppt2pptx."""

import os
import shutil
import sys
import tempfile

from . import APP_NAME


def app_data_dir() -> str:
    """Base directory for ppt2pptx data (the downloaded LibreOffice engine, etc.)."""
    if os.environ.get("PPT2PPTX_DATA_DIR"):
        return os.environ["PPT2PPTX_DATA_DIR"]
    if sys.platform.startswith("win"):
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        return os.path.join(base, APP_NAME)
    # Linux / macOS: respect XDG
    base = os.environ.get("XDG_DATA_HOME") or os.path.join(
        os.path.expanduser("~"), ".local", "share"
    )
    return os.path.join(base, APP_NAME)


def engine_dir() -> str:
    """Directory where the bundled/auto-downloaded LibreOffice engine lives."""
    return os.path.join(app_data_dir(), "engine")


def temp_dir() -> str:
    """Scratch space for downloads and worker profiles."""
    d = os.path.join(app_data_dir(), "tmp")
    os.makedirs(d, exist_ok=True)
    return d


def as_file_url(path: str) -> str:
    """Convert an absolute path to a file:// URL (used for -env:UserInstallation)."""
    p = os.path.abspath(path)
    if sys.platform.startswith("win"):
        p = p.replace("\\", "/")
        if not p.startswith("/"):
            p = "/" + p
    # percent-encode characters that are not URL-safe
    from urllib.parse import quote

    return "file://" + quote(p, safe="/")


def short_tempdir(prefix: str) -> str:
    """A fresh temporary directory inside our scratch space (short paths matter on Windows)."""
    return tempfile.mkdtemp(prefix=prefix, dir=temp_dir())


def get_short_path(path: str) -> str:
    """Windows: the 8.3 short form of `path` (no spaces), unchanged if unavailable.

    Some LibreOffice operations are sensitive to spaces in the paths we pass
    it; where the volume supports short names this sidesteps the issue.
    """
    if not sys.platform.startswith("win"):
        return path
    try:
        import ctypes

        get_short = ctypes.windll.kernel32.GetShortPathNameW
        n = get_short(path, None, 0)
        if n:
            buf = ctypes.create_unicode_buffer(n)
            get_short(path, buf, n)
            if buf.value:
                return buf.value
    except Exception:
        pass
    return path


# ---------------------------------------------------------------------------
# safety: the app must only ever delete things inside its own data area
# ---------------------------------------------------------------------------

def is_owned_path(path: str) -> bool:
    """True when `path` is the ppt2pptx data area itself or inside it."""
    real = os.path.realpath(os.path.abspath(path))
    for base in (app_data_dir(), os.environ.get("PPT2PPTX_DATA_DIR") or ""):
        if not base:
            continue
        b = os.path.realpath(os.path.abspath(base))
        if real == b or real.startswith(b.rstrip(os.sep) + os.sep):
            return True
    return False


def rmtree_owned(path: str) -> None:
    """Delete a directory tree, refusing anything outside the ppt2pptx data area."""
    if not is_owned_path(path):
        raise PermissionError(
            f"ppt2pptx refuses to delete paths outside its own data area: {path}"
        )
    shutil.rmtree(path, ignore_errors=True)


def remove_owned(path: str) -> None:
    """Delete a single file, refusing anything outside the ppt2pptx data area."""
    if not is_owned_path(path):
        raise PermissionError(
            f"ppt2pptx refuses to delete paths outside its own data area: {path}"
        )
    try:
        os.remove(path)
    except FileNotFoundError:
        pass
