"""Filesystem locations used by ppt2pptx."""

import os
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
