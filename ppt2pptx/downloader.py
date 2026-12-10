"""Minimal download helpers built on urllib (no third-party deps)."""

import os
import urllib.error
import urllib.request

USER_AGENT = "ppt2pptx/1.0 (+batch ppt to pptx converter)"

CHUNK = 1024 * 256  # 256 KiB


class DownloadCancelled(Exception):
    pass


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
) -> str:
    """Stream a file to dest_path, reporting (bytes_done, bytes_total) via progress_cb.

    Skips the download when dest_path already exists with the expected size.
    Raises DownloadCancelled if cancel_event is set.
    """
    os.makedirs(os.path.dirname(os.path.abspath(dest_path)), exist_ok=True)
    expected = probe(url, timeout=timeout)
    if expected and os.path.exists(dest_path) and os.path.getsize(dest_path) == expected:
        if progress_cb:
            progress_cb(expected, expected)
        return dest_path

    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    partial = dest_path + ".part"
    with urllib.request.urlopen(req, timeout=timeout) as resp, open(partial, "wb") as out:
        total = int(resp.headers.get("Content-Length") or 0) or expected or 0
        done = 0
        while True:
            if cancel_event is not None and cancel_event.is_set():
                raise DownloadCancelled()
            chunk = resp.read(CHUNK)
            if not chunk:
                break
            out.write(chunk)
            done += len(chunk)
            if progress_cb:
                progress_cb(done, total)
    os.replace(partial, dest_path)
    return dest_path
