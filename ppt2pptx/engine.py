"""Locate or provision a LibreOffice runtime used as the conversion engine.

Priority order:
1. PPT2PPTX_SOFFICE environment variable (explicit user override).
2. A previously provisioned engine under the app data dir.
3. A system-installed LibreOffice (fast path: nothing to download).
4. Auto-download + extraction of a portable runtime into the app data dir:
   - Linux:  official LibreOffice AppImage, pre-extracted with --appimage-extract
             (so libfuse2 is not required).
   - Windows: official LibreOffice Portable (.paf.exe), silently unpacked with /S.

After the one-time download everything works fully offline.
"""

import os
import shutil
import subprocess
import sys
import time

from . import downloader, paths

# Pinned, known-good engine versions (tried in order; first available wins).
WIN_PORTABLE_VERSIONS = ["26.2.4", "26.2.1", "25.2.3"]
MAC_DMG_VERSIONS = ["26.8.3", "26.8.2", "26.2.7", "25.8.5"]

LINUX_APPIMAGE_URLS = [
    "https://appimages.libreitalia.org/LibreOffice-latest.basic-x86_64.AppImage",
    "https://libreoffice.soluzioniopen.com/LibreOffice-latest.basic-x86_64.AppImage",
]
# TDF redirects geo-nearest; the others are large, well-maintained mirrors.
TDF_MIRRORS = [
    "https://download.documentfoundation.org",
    "https://ftp.osuosl.org/pub/tdf",
    "https://mirrors.aliyun.com",
    "https://mirror.kumi.systems/tdf",
    "https://mirrors.ravidwivedi.in/tdf",
]
WIN_PORTABLE_PATH = "libreoffice/portable/{v}/LibreOfficePortable_{v}_MultilingualStandard.paf.exe"
MAC_DMG_PATH = "libreoffice/stable/{v}/mac/{arch}/LibreOffice_{v}_MacOS_{arch}.dmg"

INSTALL_TIMEOUT = 60 * 20  # 20 min for unpacking


class EngineError(Exception):
    pass


class SofficeNotFound(EngineError):
    """Raised when the engine unpacked but soffice could not be located."""


class Engine:
    def __init__(self, soffice_path: str, source: str):
        self.soffice_path = soffice_path
        self.source = source  # "override" | "app" | "system"

    def version(self) -> str:
        try:
            out = subprocess.run(
                [self.soffice_path, "--version"],
                capture_output=True,
                text=True,
                timeout=120,
            )
            return (out.stdout or out.stderr).strip().splitlines()[0] if (out.stdout or out.stderr) else "?"
        except Exception:
            return "?"


_validation_cache: dict[str, bool] = {}

# Files every LibreOffice program directory must contain. Their absence means
# the installation is partial/damaged (e.g. antivirus quarantined files) and
# soffice will fail with misleading errors like 'bootstrap.ini is corrupt'.
_ENGINE_ESSENTIALS = ("bootstrap.ini", "fundamental.ini", "soffice.bin", "version.ini")


# Essential file pairs per LibreOffice program dir: .ini (Windows/macOS/portable)
# and .rc (Linux distro builds).
_ENGINE_ESSENTIAL_PAIRS = (
    ("bootstrap.ini", "bootstraprc"),
    ("fundamental.ini", "fundamentalrc"),
    ("soffice.bin", "soffice.bin"),
    ("version.ini", "versionrc"),
)


def _prog_dir_complete(prog: str) -> bool:
    return all(
        any(os.path.exists(os.path.join(prog, name)) for name in pair)
        for pair in _ENGINE_ESSENTIAL_PAIRS
    )


def _engine_complete(soffice_path: str) -> bool:
    """Cheap structural check: the (real) program dir contains the essentials."""
    prog = os.path.dirname(os.path.abspath(soffice_path))
    if _prog_dir_complete(prog):
        return True
    # Resolve symlinks (e.g. /usr/bin/soffice -> /usr/lib(64)/libreoffice/program/soffice)
    realprog = os.path.dirname(os.path.realpath(os.path.abspath(soffice_path)))
    if realprog != prog and _prog_dir_complete(realprog):
        return True
    if sys.platform.startswith("win"):
        return False
    # POSIX wrapper scripts (a plain shell script, not a symlink) keep their
    # program dir elsewhere — probe standard install locations, but only
    # accept a dir that actually contains a launcher with the same name
    # (so an unrelated system install can't vouch for an arbitrary tree).
    import glob as _g

    launcher = os.path.basename(soffice_path)
    patterns = [
        "/usr/lib/libreoffice/program",
        "/usr/lib64/libreoffice/program",
        "/opt/libreoffice*/program",
        "/snap/libreoffice/current/usr/lib/libreoffice/program",
    ]
    for pat in patterns:
        for d in sorted(_g.glob(pat)):
            if _prog_dir_complete(d) and os.path.exists(os.path.join(d, launcher)):
                return True
    return False


def validate_engine(soffice_path: str) -> bool:
    """Public wrapper: is this engine complete AND able to convert for real?"""
    return _smoke_test(soffice_path)


def _smoke_test(soffice_path: str) -> bool:
    """Check that an engine binary actually converts.

    Runs a real conversion of a tiny embedded flat-XML presentation. A plain
    '--version' check is not enough: broken or partially-uninstalled system
    LibreOffice installs can print a version but fail on every conversion
    (e.g. 'bootstrap.ini is corrupt' on Windows).
    """
    import base64

    key = os.path.normcase(os.path.abspath(soffice_path))
    if key in _validation_cache:
        return _validation_cache[key]
    if not _engine_complete(soffice_path):
        _validation_cache[key] = False
        return False
    ok = False
    tmp = None
    try:
        from . import enginetest, paths

        tmp = paths.short_tempdir("engtest-")
        doc = os.path.join(tmp, "engine_check.fodp")
        with open(doc, "wb") as f:
            f.write(base64.b64decode(enginetest.PPT_BASE64))
        out = os.path.join(tmp, "out")
        cmd = [
            soffice_path,
            "--headless",
            "--invisible",
            "--norestore",
            "--nolockcheck",
            "--nologo",
            "--nodefault",
            "--convert-to",
            "pptx",
            "--outdir",
            out,
            doc,
        ]
        r = subprocess.run(
            cmd,
            capture_output=True,
            timeout=240,
            creationflags=subprocess.CREATE_NO_WINDOW if hasattr(subprocess, "CREATE_NO_WINDOW") else 0,
        )
        ok = r.returncode == 0 and os.path.exists(os.path.join(out, "engine_check.pptx"))
    except Exception:
        ok = False
    finally:
        if tmp:
            paths.rmtree_owned(tmp)
    _validation_cache[key] = ok
    return ok


# ---------------------------------------------------------------------------
# discovery
# ---------------------------------------------------------------------------

def _marker_path() -> str:
    return os.path.join(paths.engine_dir(), "soffice.txt")


def find_system_soffice() -> str | None:
    exe = "soffice.exe" if sys.platform.startswith("win") else "soffice"
    found = shutil.which(exe)
    if found:
        return found
    # Common install locations not always on PATH.
    if sys.platform.startswith("win"):
        import glob as _g

        for pat in (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ):
            hits = _g.glob(pat)
            if hits:
                return hits[0]
    elif sys.platform == "darwin":
        p = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        if os.path.exists(p):
            return p
    return None


def find_app_engine() -> str | None:
    marker = _marker_path()
    if os.path.exists(marker):
        with open(marker, encoding="utf-8") as f:
            p = f.read().strip()
        if p and os.path.exists(p):
            return p
    return None


def _write_marker(soffice_path: str) -> None:
    os.makedirs(paths.engine_dir(), exist_ok=True)
    with open(_marker_path(), "w", encoding="utf-8") as f:
        f.write(soffice_path)


def get_engine(skip_system: bool = False) -> Engine | None:
    """Return an engine without any downloading, or None.

    A system LibreOffice is only accepted if it passes a real-conversion
    check; broken or leftover installs are ignored so the portable engine
    gets downloaded instead.
    """
    override = os.environ.get("PPT2PPTX_SOFFICE")
    if override and os.path.exists(override):
        return Engine(override, "override")
    app = find_app_engine()
    if app:
        if _engine_complete(app):
            return Engine(app, "app")
        # The engine on disk is partial/damaged (e.g. antivirus quarantined
        # files) — forget it so a fresh one gets provisioned.
        try:
            os.remove(_marker_path())
        except OSError:
            pass
        engine_dir = paths.engine_dir()
        if os.path.exists(engine_dir):
            paths.rmtree_owned(os.path.join(engine_dir, "LibreOfficePortable"))
            paths.rmtree_owned(os.path.join(engine_dir, "LibreOffice.app"))
            paths.rmtree_owned(os.path.join(engine_dir, "lo"))
            paths.rmtree_owned(os.path.join(engine_dir, "stage"))
    if not skip_system:
        syslo = find_system_soffice()
        if syslo and _smoke_test(syslo):
            return Engine(syslo, "system")
    return None


# ---------------------------------------------------------------------------
# provisioning (first-run download)
# ---------------------------------------------------------------------------

def ensure_engine(progress_cb=None, cancel_event=None, skip_system: bool = False) -> Engine:
    """Get a usable engine, downloading and unpacking one if needed."""
    eng = get_engine(skip_system=skip_system)
    if eng:
        return eng
    if sys.platform.startswith("win"):
        soffice = _provision_windows(progress_cb, cancel_event)
    elif sys.platform == "darwin":
        soffice = _provision_darwin(progress_cb, cancel_event)
    else:
        soffice = _provision_linux(progress_cb, cancel_event)
    if not _engine_complete(soffice):
        raise EngineError(
            "The engine unpacked incompletely — essential LibreOffice files are missing. "
            "This is usually antivirus interference or a disk problem. "
            "Use Tools → Remove downloaded engine and try again, ideally with an "
            "antivirus exclusion for ppt2pptx's data folder."
        )
    if not _smoke_test(soffice):
        raise EngineError("The engine was unpacked but failed its conversion check.")
    _write_marker(soffice)
    return Engine(soffice, "app")


def reset_engine() -> None:
    """Delete the app-provisioned engine (e.g. to force a re-download/update)."""
    if os.environ.get("PPT2PPTX_SOFFICE"):
        return
    _validation_cache.clear()
    ed = paths.engine_dir()
    if os.path.exists(ed):
        paths.rmtree_owned(ed)


def register_manual_soffice(soffice_path: str) -> Engine:
    """Use a user-located soffice.exe (e.g. from the unpacked portable folder)."""
    p = os.path.abspath(soffice_path)
    if not os.path.exists(p):
        raise EngineError(f"File not found: {p}")
    if not _smoke_test(p):
        raise EngineError(f"That file is not a working LibreOffice executable: {p}")
    _write_marker(p)
    return Engine(p, "app")


def _report(progress_cb, stage: str, done: float, total: float, detail: str = "") -> None:
    if progress_cb:
        try:
            progress_cb(stage, done, total, detail)
        except Exception:
            pass


def _cancelled(cancel_event) -> bool:
    return bool(cancel_event is not None and cancel_event.is_set())


def _download_engine(urls: list[str], dest_path: str, progress_cb=None, cancel_event=None) -> None:
    """Download from the first usable mirror; switch mirrors when slow/stalled."""
    from urllib.parse import urlparse

    def progress(d, t):
        _report(progress_cb, "download", d, t, "Downloading LibreOffice engine…")

    def on_mirror(_i, url):
        _report(progress_cb, "download", 0, 0, f"Downloading LibreOffice engine ({urlparse(url).netloc})…")

    downloader.download_any(urls, dest_path, progress_cb=progress, cancel_event=cancel_event, on_mirror=on_mirror)


# -- Linux ------------------------------------------------------------------

def _provision_linux(progress_cb=None, cancel_event=None) -> str:
    ed = paths.engine_dir()
    os.makedirs(ed, exist_ok=True)

    _report(progress_cb, "download", 0.0, 0.0, "Downloading LibreOffice AppImage (~287 MB)…")
    appimage = os.path.join(paths.temp_dir(), os.path.basename(LINUX_APPIMAGE_URLS[0]))
    _download_engine(LINUX_APPIMAGE_URLS, appimage, progress_cb, cancel_event)
    if _cancelled(cancel_event):
        raise downloader.DownloadCancelled()

    if os.access(appimage, os.X_OK) is False:
        os.chmod(appimage, 0o755)

    _report(progress_cb, "extract", 0.0, 1.0, "Unpacking engine…")
    extract_dir = os.path.join(ed, "lo")
    if os.path.exists(extract_dir):
        paths.rmtree_owned(extract_dir)
    os.makedirs(extract_dir, exist_ok=True)
    subprocess.run(
        [appimage, "--appimage-extract"],
        cwd=extract_dir,
        check=True,
        timeout=INSTALL_TIMEOUT,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    paths.remove_owned(appimage)  # keep only the extracted tree

    # The extracted tree is <extract_dir>/squashfs-root/...
    soffice = _find_first(
        extract_dir,
        ["opt/libreoffice*/program/soffice", "usr/lib/libreoffice/program/soffice", "usr/bin/soffice"],
    )
    if not soffice:
        raise EngineError("Extracted AppImage does not contain a soffice launcher.")
    if not os.access(soffice, os.X_OK):
        os.chmod(soffice, 0o755)
    return soffice


# -- Windows ----------------------------------------------------------------

def _provision_darwin(progress_cb=None, cancel_event=None) -> str:
    """macOS: download the official LibreOffice .dmg, mount read-only and copy
    LibreOffice.app into the app data folder (no installation)."""
    import platform as _platform

    ed = paths.engine_dir()
    os.makedirs(ed, exist_ok=True)

    arch = "aarch64" if _platform.machine() in ("arm64", "aarch64") else "x86_64"
    dmg_path = None
    for v in MAC_DMG_VERSIONS:
        urls = [f"{base}/{MAC_DMG_PATH.format(v=v, arch=arch)}" for base in TDF_MIRRORS]
        if all(downloader.probe(u) is None for u in urls[:2]):
            continue
        _report(progress_cb, "download", 0.0, 0.0, f"Downloading LibreOffice {v} (~330 MB)…")
        dmg_path = os.path.join(paths.temp_dir(), os.path.basename(urls[0]))
        try:
            _download_engine(urls, dmg_path, progress_cb, cancel_event)
            break
        except downloader.DownloadCancelled:
            raise
        except Exception:
            dmg_path = None
            continue
    if not dmg_path:
        raise EngineError("Could not download the LibreOffice disk image from any mirror.")
    if _cancelled(cancel_event):
        raise downloader.DownloadCancelled()

    _report(progress_cb, "extract", 0.0, 0.0, "Copying LibreOffice.app…")
    app_dst = os.path.join(ed, "LibreOffice.app")
    if os.path.exists(app_dst):
        paths.rmtree_owned(app_dst)
    mount = paths.short_tempdir("lo-dmg-")
    try:
        subprocess.run(
            ["hdiutil", "attach", "-nobrowse", "-readonly", "-mountpoint", mount, dmg_path],
            check=True,
            timeout=600,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        app_src = _find_first(mount, ["*.app"])
        if not app_src:
            raise EngineError("LibreOffice.app was not found inside the disk image.")
        shutil.copytree(app_src, app_dst, symlinks=True)
    finally:
        subprocess.run(["hdiutil", "detach", mount, "-force"], capture_output=True, timeout=120)
        paths.rmtree_owned(mount)
        paths.remove_owned(dmg_path)

    soffice = os.path.join(app_dst, "Contents", "MacOS", "soffice")
    if not os.path.exists(soffice):
        raise EngineError("Copied LibreOffice.app does not contain a soffice launcher.")
    return soffice


def _provision_windows(progress_cb=None, cancel_event=None) -> str:
    ed = paths.engine_dir()
    stage = os.path.join(ed, "stage")
    # A clean stage: leftover partial trees from earlier killed installs would
    # otherwise be picked up by the post-install search.
    for stale in ("stage", "LibreOfficePortable", "LibreOffice.app", "lo"):
        p = os.path.join(ed, stale)
        if os.path.exists(p):
            paths.rmtree_owned(p)
    os.makedirs(stage, exist_ok=True)

    paf_path = None
    for v in WIN_PORTABLE_VERSIONS:
        urls = [f"{base}/{WIN_PORTABLE_PATH.format(v=v)}" for base in TDF_MIRRORS]
        if all(downloader.probe(u) is None for u in urls[:2]):
            continue
        _report(progress_cb, "download", 0.0, 0.0, f"Downloading LibreOffice Portable {v} (~214 MB)…")
        paf_path = os.path.join(paths.temp_dir(), os.path.basename(urls[0]))
        try:
            _download_engine(urls, paf_path, progress_cb, cancel_event)
            break
        except downloader.DownloadCancelled:
            raise
        except Exception:
            paf_path = None
            continue
    if not paf_path:
        raise EngineError("Could not download LibreOffice Portable from any mirror.")
    if _cancelled(cancel_event):
        raise downloader.DownloadCancelled()

    _report(progress_cb, "extract", 0.0, 0.0, "Installing engine (extracting ~1.5 GB)…")
    watch_roots = [stage, paths.temp_dir()]
    _run_paf_installer(paf_path, stage, progress_cb, cancel_event, watch_roots=watch_roots)
    paths.remove_owned(paf_path)

    soffice = _locate_installed_soffice(watch_roots + [ed])
    if not soffice:
        raise SofficeNotFound(
            "LibreOffice Portable was unpacked but soffice.exe was not found in the "
            "app data folder. It may have been installed elsewhere via the setup "
            "window — you can point the app to it manually."
        )
    return soffice


def _run_paf_installer(
    paf_path: str,
    stage: str,
    progress_cb=None,
    cancel_event=None,
    watch_roots: list[str] | None = None,
) -> None:
    """Run the PortableApps (NSIS) installer and wait for it to finish.

    With /S the installer runs in 'auto' mode: a window may appear and
    auto-advance, and during solid-LZMA decompression the destination folder
    can legitimately receive no writes for minutes. So we never kill it for
    stalling — we only show progress (with a hint if writes pause) and abort
    on the hard timeout or a non-zero exit.
    """
    flags = subprocess.CREATE_NO_WINDOW if hasattr(subprocess, "CREATE_NO_WINDOW") else 0
    proc = subprocess.Popen([paf_path, f"/DESTINATION={stage}", "/S"], creationflags=flags)
    roots = watch_roots or [stage]
    start = time.time()
    last_size = -1
    last_growth = start
    ticks = 0
    while True:
        time.sleep(2)
        if _cancelled(cancel_event):
            proc.kill()
            raise downloader.DownloadCancelled()
        rc = proc.poll()
        if rc is not None:
            break
        ticks += 1
        if ticks % 5 == 0:  # every ~10 s
            size = sum(_dir_size(r) for r in roots)
            if size > last_size:
                last_size = size
                last_growth = time.time()
            now = time.time()
            elapsed = int(now - start)
            mins, secs = divmod(elapsed, 60)
            detail = f"Installing engine… {size // (1 << 20)} MB extracted ({mins}m {secs:02d}s elapsed)"
            if now - last_growth > 60:
                detail += " — if a setup window is open, please complete it"
            _report(progress_cb, "extract", size, 1.6 * (1 << 30), detail)
        if time.time() - start > 45 * 60:
            proc.kill()
            raise EngineError(
                "The engine installer did not finish within 45 minutes. "
                "If a setup window was open, it may not have been completed — "
                "use Tools → Remove downloaded engine and try again."
            )
    if proc.returncode != 0:
        raise EngineError(
            f"The engine installer was closed before finishing (code {proc.returncode}). "
            "Use Tools → Remove downloaded engine and try again."
        )


def _locate_installed_soffice(roots: list[str]) -> str | None:
    """Find soffice.exe after the PortableApps install, wherever it landed.

    1. The standard destination (<root>/LibreOfficePortable/App/LibreOffice/program).
    2. A recursive search of the app data folders.
    3. The default 'PortableApps' folders on existing drive roots.
    The installed LibreOfficePortable folder is relocated into the engine
    directory so the marker always points inside our data area.
    """
    import glob as _glob
    import string as _string

    for root in roots:
        known = os.path.join(root, "LibreOfficePortable", "App", "LibreOffice", "program", "soffice.exe")
        if os.path.exists(known):
            return _normalize_installed(known)
    for root in roots:
        if os.path.isdir(root):
            for dirpath, _dirs, files in os.walk(root):
                if "soffice.exe" in files:
                    return _normalize_installed(os.path.join(dirpath, "soffice.exe"))
    # Default 'PortableApps' locations (e.g. C:\\PortableApps if the user accepted it)
    for letter in _string.ascii_uppercase:
        drv = f"{letter}:\\"
        if not os.path.exists(drv):
            continue
        for pat in (
            os.path.join(drv, "PortableApps", "*", "App", "LibreOffice", "program", "soffice.exe"),
            os.path.join(drv, "PortableApps", "LibreOfficePortable", "App", "LibreOffice", "program", "soffice.exe"),
        ):
            for hit in sorted(_glob.glob(pat)):
                return hit  # outside our data dir; use as-is, do not move
    return None


def _portable_root(soffice_path: str) -> str | None:
    """Given .../LibreOfficePortable/App/LibreOffice/program/soffice.exe, return the
    LibreOfficePortable folder, or None if the layout is unexpected."""
    d = os.path.dirname(soffice_path)
    for _ in range(8):
        parent = os.path.dirname(d)
        if os.path.basename(d) == "LibreOffice" and os.path.basename(parent) == "App":
            root = os.path.dirname(parent)
            return root
        d = parent
    return None


def _normalize_installed(soffice_path: str) -> str:
    """Move an installed LibreOfficePortable folder into the engine dir (rename on
    the same volume, so effectively instant)."""
    root = _portable_root(soffice_path)
    target_root = os.path.join(paths.engine_dir(), "LibreOfficePortable")
    if not root or os.path.abspath(root) == os.path.abspath(target_root):
        return soffice_path
    if os.path.exists(target_root):
        paths.rmtree_owned(target_root)
    try:
        shutil.move(root, target_root)
        rel = os.path.relpath(soffice_path, root)
        return os.path.join(target_root, rel)
    except OSError:
        return soffice_path  # cross-device or locked; use it where it is


def _dir_size(root: str) -> int:
    total = 0
    for dirpath, _dirs, files in os.walk(root):
        for f in files:
            try:
                total += os.path.getsize(os.path.join(dirpath, f))
            except OSError:
                pass
    return total


def _find_first(root: str, rel_candidates: list[str]) -> str | None:
    import glob as _glob

    for rel in rel_candidates:
        for p in sorted(_glob.glob(os.path.join(root, rel))):
            if os.path.exists(p):
                return p
    # Fallback: recursive search for the file name.
    for rel in rel_candidates:
        name = os.path.basename(rel)
        for dirpath, _dirs, files in os.walk(root):
            if name in files:
                return os.path.join(dirpath, name)
    return None
