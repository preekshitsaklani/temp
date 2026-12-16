"""Measurements for the "PDFs are slow" investigation. Observations only; no conclusions are drawn here.

What it measures, locally:
  * how long reading, hashing and parsing the file takes (separates disk/sync delays from viewer delays),
  * the file's OneDrive state (online-only files are downloaded on open),
  * a snapshot of processes commonly involved in opening protected PDFs (viewer, sync, antivirus,
    protection client), if psutil is installed.
"""

import hashlib
import os
import time

from . import detect

try:
    import psutil
except ImportError:                                  # pragma: no cover
    psutil = None

WATCHED_PROCESSES = {
    "acrord32.exe": "Adobe Acrobat Reader", "acrobat.exe": "Adobe Acrobat",
    "acrocef.exe": "Acrobat helper", "rdrcef.exe": "Reader helper",
    "onedrive.exe": "OneDrive sync", "msmpeng.exe": "Microsoft Defender Antivirus",
    "mssense.exe": "Microsoft Defender for Endpoint", "msip.app.exe": "Purview Information Protection client",
    "msedge.exe": "Microsoft Edge", "chrome.exe": "Google Chrome",
}


def time_file(path, repeats=3):
    """Time stat, read+hash and parse separately, several times (the first read may be uncached)."""
    path = os.fspath(path)
    attrs = detect.file_attributes(path) if os.path.exists(path) else None
    result = {"path": path, "attributes": detect.describe_attributes(attrs), "runs": []}
    if attrs is not None and attrs & detect.CLOUD_ONLY_MASK:
        result["note"] = "online-only placeholder: not read (reading would download it)"
        return result
    for _ in range(repeats):
        run = {}
        start = time.perf_counter()
        os.stat(path)
        run["stat_s"] = round(time.perf_counter() - start, 5)
        start = time.perf_counter()
        with open(path, "rb") as handle:
            data = handle.read()
        hashlib.sha256(data).hexdigest()
        run["read_hash_s"] = round(time.perf_counter() - start, 5)
        run["bytes"] = len(data)
        parser = detect.backend()
        if parser and data.startswith(detect.PDF_MAGIC):
            start = time.perf_counter()
            try:
                if parser == "pymupdf":
                    doc = detect.pymupdf.open(stream=data, filetype="pdf")
                    for page in doc:
                        page.get_text("text")
                    doc.close()
                else:
                    import io
                    for page in detect.pypdf.PdfReader(io.BytesIO(data)).pages:
                        page.extract_text()
                run["parse_s"] = round(time.perf_counter() - start, 5)
                run["parser"] = parser
            except Exception as exc:
                run["parse_error"] = type(exc).__name__
        result["runs"].append(run)
    return result


def process_snapshot(sample_seconds=1.0):
    """CPU and memory of the watched processes. Requires psutil; returns [] without it."""
    if psutil is None:
        return []
    procs = []
    for proc in psutil.process_iter(["pid", "name"]):
        name = (proc.info.get("name") or "").lower()
        if name in WATCHED_PROCESSES:
            try:
                proc.cpu_percent(None)
                procs.append(proc)
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                continue
    time.sleep(sample_seconds)
    rows = []
    for proc in procs:
        try:
            with proc.oneshot():
                rows.append({"pid": proc.pid, "name": proc.name(), "role": WATCHED_PROCESSES[proc.name().lower()],
                             "cpu_percent": proc.cpu_percent(None),
                             "memory_mb": round(proc.memory_info().rss / 1048576, 1)})
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    return sorted(rows, key=lambda r: -r["cpu_percent"])


def system_snapshot(path=None):
    info = {}
    if psutil is not None:
        info["cpu_percent"] = psutil.cpu_percent(interval=0.5)
        info["memory_percent"] = psutil.virtual_memory().percent
    if path:
        folder = os.path.dirname(os.path.abspath(os.fspath(path)))
        try:
            usage = __import__("shutil").disk_usage(folder)
            info["disk_free_gb"] = round(usage.free / 1073741824, 1)
        except OSError:
            pass
    return info
