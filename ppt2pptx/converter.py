"""Batch .ppt -> .pptx conversion using a LibreOffice (soffice) engine."""

import os
import shutil
import subprocess
import sys
import threading
import time

from . import engine as engine_mod
from . import paths

PPT_EXTS = {".ppt"}
OUTPUT_EXT = ".pptx"
SOFFICE_TIMEOUT_PER_FILE = 60 * 8  # 8 minutes per presentation

# soffice arguments shared by every invocation
BASE_ARGS = [
    "--headless",
    "--invisible",
    "--norestore",
    "--nolockcheck",
    "--nologo",
    "--nodefault",
    "--convert-to",
    "pptx:Impress MS PowerPoint 2007 XML",
]


class ConvertError(Exception):
    pass


class Cancelled(Exception):
    pass


def collect_inputs(paths_in: list[str], recursive: bool = False) -> list[str]:
    """Expand files/directories into a list of .ppt files (order-preserving, deduplicated)."""
    out: list[str] = []
    seen: set[str] = set()

    def add(p: str):
        rp = os.path.abspath(p)
        if rp not in seen and os.path.splitext(rp)[1].lower() in PPT_EXTS:
            seen.add(rp)
            out.append(rp)

    for p in paths_in:
        if os.path.isdir(p):
            if recursive:
                for dirpath, _dirs, files in os.walk(p):
                    for f in sorted(files):
                        add(os.path.join(dirpath, f))
            else:
                for f in sorted(os.listdir(p)):
                    fp = os.path.join(p, f)
                    if os.path.isfile(fp):
                        add(fp)
        elif os.path.isfile(p):
            add(p)
        else:
            raise FileNotFoundError(p)
    return out


def _env_for_profile(profile_dir: str) -> dict:
    """Environment for headless soffice runs.

    On POSIX, redirect HOME so LibreOffice cannot touch the real user profile.
    On Windows we deliberately do NOT override anything (HOME/TMP/TEMP tweaks
    are a known source of LibreOffice startup failures there); isolation comes
    from -env:UserInstallation alone.
    """
    env = os.environ.copy()
    if not sys.platform.startswith("win"):
        env["SAL_USE_VCLPLUGIN"] = "svp"  # headless rendering backend on Linux
        env["HOME"] = profile_dir
    return env


def _user_install_arg(profile_dir: str) -> str:
    return "-env:UserInstallation=" + paths.as_file_url(os.path.join(profile_dir, "profile"))


def _kill(proc: subprocess.Popen) -> None:
    try:
        if sys.platform.startswith("win"):
            subprocess.run(
                ["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                capture_output=True,
                timeout=15,
            )
        else:
            proc.terminate()
            proc.wait(timeout=15)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


def _run_soffice_chunk(
    soffice_path: str,
    files: list[str],
    outdir: str,
    cancel_event: threading.Event | None,
) -> None:
    profile_dir = paths.short_tempdir("lo-profile-")
    cmd = [soffice_path, _user_install_arg(profile_dir), *BASE_ARGS, "--outdir", outdir, *files]
    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
        env=_env_for_profile(profile_dir),
    )
    try:
        err = proc.communicate(timeout=SOFFICE_TIMEOUT_PER_FILE * len(files))[1]
    except subprocess.TimeoutExpired:
        _kill(proc)
        raise ConvertError(f"Conversion timed out after {SOFFICE_TIMEOUT_PER_FILE * len(files) // 60} minutes.")
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)
        if cancel_event is not None and cancel_event.is_set() and proc.poll() is None:
            _kill(proc)

    if cancel_event is not None and cancel_event.is_set():
        raise Cancelled()
    if proc.returncode != 0:
        tail = (err or b"").decode("utf-8", "replace").strip().splitlines()[-3:]
        raise ConvertError("soffice failed (exit {}): {}".format(proc.returncode, " | ".join(tail) or "no output"))


def _dedupe_output_names(files: list[str]) -> dict[str, str]:
    """Map each input file to the output file name it must produce.

    Same-basename inputs (e.g. a\\deck.ppt and b\\deck.ppt) would silently
    overwrite each other, so a global registry assigns every output a unique
    name: the first claim on a name wins, later ones get ' (2)', ' (3)', etc.
    """
    import re as _re

    plan: dict[str, str] = {}
    used: set[str] = set()
    for f in files:
        stem = os.path.splitext(os.path.basename(f))[0]
        base = _re.sub(r"\s*\(\d+\)$", "", stem).rstrip() or stem
        name = f"{stem}{OUTPUT_EXT}"
        if name.lower() in used:
            k = 2
            while f"{base} ({k}){OUTPUT_EXT}".lower() in used:
                k += 1
            name = f"{base} ({k}){OUTPUT_EXT}"
        used.add(name.lower())
        plan[f] = name
    return plan


def convert_batch(
    inputs: list[str],
    outdir: str,
    eng: engine_mod.Engine,
    progress_cb=None,
    cancel_event: threading.Event | None = None,
    workers: int = 4,
    overwrite: bool = True,
) -> list[dict]:
    """Convert every .ppt in `inputs` to .pptx in `outdir`.

    progress_cb receives a dict per file change:
      {"file", "index", "total", "status" ("done"|"failed"|"skipped"|"converting"), "detail"}
    Returns a list of result dicts, one per input file.
    """
    if not inputs:
        return []
    if not os.path.isdir(outdir):
        os.makedirs(outdir, exist_ok=True)
    _sweep_stale_tempdirs()

    plan = _dedupe_output_names(inputs)
    total = len(inputs)

    def report(f: str, i: int, status: str, detail: str = ""):
        if progress_cb:
            progress_cb({"file": f, "index": i, "total": total, "status": status, "detail": detail})

    # Collision handling: same-stem inputs must not share an output directory,
    # so every *later* duplicate goes into its own subfolder and is renamed after.
    dupes = [f for f, name in plan.items() if name != os.path.splitext(os.path.basename(f))[0] + OUTPUT_EXT]
    per_file_outdir: dict[str, str] = {f: outdir for f in inputs}
    final_target: dict[str, str] = {f: os.path.join(outdir, name) for f, name in plan.items()}
    # Each duplicate gets its own staging folder so concurrent conversions of
    # same-stem files cannot overwrite each other inside it.
    staging: dict[str, str] = {}
    for f in dupes:
        stage_dir = paths.short_tempdir("ppt-out-")
        per_file_outdir[f] = stage_dir
        staging[f] = stage_dir

    results: dict[str, dict] = {}

    def do_one(f: str, i: int) -> dict:
        target = final_target[f]
        if not overwrite and os.path.exists(target):
            report(f, i, "skipped", "output already exists")
            return {"file": f, "status": "skipped", "output": target, "detail": "already exists"}
        report(f, i, "converting")
        try:
            _run_soffice_chunk(eng.soffice_path, [f], per_file_outdir[f], cancel_event)
        except Cancelled:
            raise
        except Exception as e:
            detail = str(e)
            report(f, i, "failed", detail)
            return {"file": f, "status": "failed", "output": target, "detail": detail}
        stem = os.path.splitext(os.path.basename(f))[0]
        produced = os.path.join(per_file_outdir[f], stem + OUTPUT_EXT)
        if not os.path.exists(produced):
            detail = "LibreOffice produced no output (is it a valid .ppt?)"
            report(f, i, "failed", detail)
            return {"file": f, "status": "failed", "output": target, "detail": detail}
        if staging.get(f):
            os.makedirs(os.path.dirname(target), exist_ok=True)
            shutil.move(produced, target)
            try:
                os.rmdir(staging[f])
            except OSError:
                shutil.rmtree(staging[f], ignore_errors=True)
        report(f, i, "done")
        return {"file": f, "status": "done", "output": target, "detail": ""}

    # One soffice instance per file (isolated profile) => reliable isolation,
    # with N instances running in parallel for throughput.
    lock = threading.Lock()
    counter = {"i": 0}

    def worker(f: str) -> dict:
        if cancel_event is not None and cancel_event.is_set():
            raise Cancelled()
        with lock:
            counter["i"] += 1
            i = counter["i"]
        return do_one(f, i)

    from concurrent.futures import ThreadPoolExecutor

    workers = max(1, min(workers, len(inputs)))
    try:
        with ThreadPoolExecutor(max_workers=workers) as ex:
            for res in ex.map(worker, inputs):
                results[res["file"]] = res
    except (Cancelled, KeyboardInterrupt):
        raise Cancelled()

    return [results[f] for f in inputs]


def _sweep_stale_tempdirs() -> None:
    """Best-effort removal of leftover profile/staging dirs from earlier runs."""
    t = paths.temp_dir()
    now = time.time()
    for name in os.listdir(t):
        if not (name.startswith("lo-profile-") or name.startswith("ppt-out-")):
            continue
        p = os.path.join(t, name)
        try:
            if now - os.path.getmtime(p) > 600:
                shutil.rmtree(p, ignore_errors=True)
        except OSError:
            pass


def guess_default_workers() -> int:
    try:
        cpus = os.cpu_count() or 2
    except Exception:
        cpus = 2
    return max(1, min(4, cpus))
