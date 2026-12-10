"""Download helpers built on urllib (no third-party deps).

Features used by the engine provisioning code:
- streaming download with progress and cancellation
- HTTP Range resume of interrupted/partial downloads (also across mirrors,
  since mirror candidates serve byte-identical files)
- a speed watchdog: if a mirror is too slow it raises SlowMirror so the
  caller can try the next candidate
"""

import os
import time
import urllib.error
import urllib.request

USER_AGENT = "ppt2pptx/1.0 (+batch ppt to pptx converter)"

CHUNK = 1024 * 256  # 256 KiB


class DownloadCancelled(Exception):
    pass


class SlowMirror(Exception):
    """A mirror is alive but too slow to be worth using."""


def http_get(url: str, timeout: float = 30) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def probe(url: str, timeout: float = 30) -> int | None:
    """HEAD request; returns Content-Length in bytes or None if not available/OK."""
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT}, method="HEAD")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            if 200 <= resp.status < 300:
                return int(resp.headers.get("Content-Length") or 0) or None
    except (urllib.error.URLError, urllib.error.HTTPError, OSError):
        return None
    return None


def download(
    url: str,
    dest_path: str,
    progress_cb=None,
    cancel_event=None,
    timeout: float = 60,
    min_speed: int | None = 200 * 1024,
    probe_after: float = 15.0,
) -> str:
    """Stream a file to dest_path, reporting (bytes_done, bytes_total).

    - resumes from an existing dest_path + '.part' via HTTP Range (if the
      server ignores the range it restarts cleanly)
    - with min_speed set, aborts with SlowMirror when throughput stays below
      min_speed for longer than probe_after seconds
    - raises DownloadCancelled if cancel_event is set
    """
    os.makedirs(os.path.dirname(os.path.abspath(dest_path)), exist_ok=True)
    expected = probe(url, timeout=timeout)
    if expected and os.path.exists(dest_path) and os.path.getsize(dest_path) == expected:
        if progress_cb:
            progress_cb(expected, expected)
        return dest_path

    partial = dest_path + ".part"
    base = 0
    if os.path.exists(partial) and expected:
        base = os.path.getsize(partial)
        if base >= expected:
            base = 0  # stale/oversized partial; start over

    headers = {"User-Agent": USER_AGENT}
    if base:
        headers["Range"] = f"bytes={base}-"

    req = urllib.request.Request(url, headers=headers)
    try:
        resp = urllib.request.urlopen(req, timeout=timeout)
    except urllib.error.HTTPError as e:
        # A range the server can't honour comes back as 416; start over.
        if e.code in (416, 400) and base:
            if os.path.exists(partial):
                os.remove(partial)
            return download(
                url,
                dest_path,
                progress_cb,
                cancel_event,
                timeout,
                min_speed,
                probe_after,
            )
        raise

    start_t = time.monotonic()
    last_progress_t = start_t
    last_progress_bytes = base
    aborted_slow = False
    try:
        with resp, open(partial, "ab" if base else "wb") as out:
            total = int(resp.headers.get("Content-Length") or 0) or expected or 0
            if base and total:
                total += base
            done = base
            if progress_cb:
                progress_cb(done, total)
            while True:
                if cancel_event is not None and cancel_event.is_set():
                    raise DownloadCancelled()
                chunk = resp.read(CHUNK)
                if not chunk:
                    break
                out.write(chunk)
                done += len(chunk)
                if done - last_progress_bytes >= CHUNK:
                    last_progress_bytes = done
                    last_progress_t = time.monotonic()
                if progress_cb:
                    progress_cb(done, total)
                if min_speed and (done - base) > 0:
                    now = time.monotonic()
                    # Stalled: no data at all for a while.
                    if now - last_progress_t > 20.0:
                        aborted_slow = True
                        raise SlowMirror("stalled")
                    # Cumulative average too low after the probe window.
                    elapsed = now - start_t
                    if elapsed > probe_after and (done - base) / elapsed < min_speed:
                        aborted_slow = True
                        raise SlowMirror(f"{(done - base) / elapsed / 1024:.0f} KB/s")
    except SlowMirror:
        raise
    finally:
        if aborted_slow:
            pass  # keep the .part so the next mirror can resume it

    os.replace(partial, dest_path)
    return dest_path


def download_any(
    urls: list[str],
    dest_path: str,
    progress_cb=None,
    cancel_event=None,
    min_speed: int | None = 200 * 1024,
    on_mirror=None,
) -> str:
    """Try each candidate URL in order until one completes.

    A mirror that is too slow raises SlowMirror internally and the next
    candidate is tried; the .part file is kept so the next attempt resumes.
    on_mirror(index, url) is called before each attempt (for status text).
    """
    last_err: Exception | None = None
    for i, url in enumerate(urls):
        if cancel_event is not None and cancel_event.is_set():
            raise DownloadCancelled()
        if on_mirror:
            try:
                on_mirror(i, url)
            except Exception:
                pass
        try:
            return download(
                url,
                dest_path,
                progress_cb=progress_cb,
                cancel_event=cancel_event,
                min_speed=min_speed,
            )
        except DownloadCancelled:
            raise
        except SlowMirror:
            continue
        except Exception as e:  # unreachable mirror, 404, …
            last_err = e
            continue
    raise last_err or RuntimeError("All download locations failed.")
