"""Integrity safeguards: hashes, baselines, verified backups, atomic publishing, readiness.

Matching hashes prove the bytes did not change; they do not prove the file opens (a protected PDF
also needs a valid licence). Different hashes prove the bytes changed; they do not prove corruption
(a legitimate save also changes them). Every result therefore reports the detect status as well.
"""

import datetime
import hashlib
import json
import os
import shutil
import stat
import time

from . import detect

CHUNK = 1024 * 1024


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(CHUNK), b""):
            digest.update(block)
    return digest.hexdigest()


def snapshot(path, read_cloud_only=False):
    """Hash + size + mtime + attributes + detect status for one file."""
    finding = detect.diagnose(path, read_cloud_only=read_cloud_only)
    entry = {"path": os.path.abspath(os.fspath(path)), "status": finding.status, "sha256": finding.sha256,
             "size": finding.size, "pages": finding.pages, "attributes": finding.attributes,
             "label_ids": finding.label_ids, "mtime_ns": None}
    try:
        entry["mtime_ns"] = os.stat(path).st_mtime_ns
    except OSError:
        pass
    return entry


def _now():
    return datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds")


def load_manifest(manifest_path):
    if not os.path.exists(manifest_path):
        return {"created": None, "files": {}}
    with open(manifest_path, encoding="utf-8") as handle:
        return json.load(handle)


def save_manifest(manifest, manifest_path):
    """Write the manifest atomically (temporary file in the same folder, then replace)."""
    folder = os.path.dirname(os.path.abspath(manifest_path))
    os.makedirs(folder, exist_ok=True)
    temp = os.path.join(folder, f".{os.path.basename(manifest_path)}.{os.getpid()}.tmp")
    with open(temp, "w", encoding="utf-8") as handle:
        json.dump(manifest, handle, indent=2)
        handle.flush()
        os.fsync(handle.fileno())
    os.replace(temp, manifest_path)


def record_baseline(paths, manifest_path, read_cloud_only=False):
    """Add or refresh the known-good entry for each path. Only files that read correctly are recorded."""
    manifest = load_manifest(manifest_path)
    manifest["created"] = manifest.get("created") or _now()
    results = []
    for path in paths:
        entry = snapshot(path, read_cloud_only)
        entry["recorded"] = _now()
        if entry["status"] in ("OK", "PERMISSIONS_RESTRICTED", "PURVIEW_PROTECTED", "PASSWORD_PROTECTED"):
            manifest["files"][entry["path"]] = entry
            entry["baseline"] = "recorded"
        else:
            entry["baseline"] = "not recorded: file is not in a good state"
        results.append(entry)
    save_manifest(manifest, manifest_path)
    return results


def compare(path, manifest, read_cloud_only=False):
    """Compare a file with its baseline. Verdicts: UNCHANGED, CHANGED, NO_BASELINE, MISSING, NOT_READ."""
    current = snapshot(path, read_cloud_only)
    base = manifest.get("files", {}).get(current["path"])
    result = {"path": current["path"], "status": current["status"], "sha256": current["sha256"],
              "size": current["size"], "baseline_sha256": base and base["sha256"], "notes": []}
    if base is None:
        result["verdict"] = "NO_BASELINE"
    elif current["status"] == "MISSING":
        result["verdict"] = "MISSING"
    elif current["sha256"] is None:
        result["verdict"] = "NOT_READ"
        result["notes"].append(f"file could not be read ({current['status']}); bytes not compared")
    elif current["sha256"] == base["sha256"]:
        result["verdict"] = "UNCHANGED"
        if current["status"] != base["status"]:
            result["notes"].append(f"same bytes, but status is now {current['status']} (was {base['status']}): "
                                   "the problem is outside the file (access, licence, viewer)")
    else:
        result["verdict"] = "CHANGED"
        result["notes"].append(f"size {base['size']} -> {current['size']}; "
                               f"modified time changed: {base.get('mtime_ns') != current['mtime_ns']}")
    return result


def verify_baseline(manifest_path, paths=None, read_cloud_only=False):
    manifest = load_manifest(manifest_path)
    targets = paths or list(manifest.get("files", {}))
    return [compare(path, manifest, read_cloud_only) for path in targets]


def backup(path, vault_dir):
    """Copy the file byte-for-byte into the vault and prove the copy matches.

    The copy keeps whatever protection the original has (a protected PDF stays encrypted).
    An existing identical backup is reused; nothing in the vault is ever overwritten.
    """
    source = os.fspath(path)
    digest = sha256_file(source)
    stem, ext = os.path.splitext(os.path.basename(source))
    os.makedirs(vault_dir, exist_ok=True)
    target = os.path.join(vault_dir, f"{stem}__{digest[:12]}{ext}")
    if os.path.exists(target):
        if sha256_file(target) == digest:
            return {"source": source, "backup": target, "sha256": digest, "result": "already backed up"}
        raise RuntimeError(f"A different file already exists at {target}; nothing was overwritten.")
    with open(source, "rb") as reader, open(target, "xb") as writer:
        shutil.copyfileobj(reader, writer, CHUNK)
        writer.flush()
        os.fsync(writer.fileno())
    copied = sha256_file(target)
    if copied != digest:
        os.remove(target)
        raise RuntimeError("Backup copy did not match the original and was removed.")
    if sha256_file(source) != digest:
        raise RuntimeError("The original changed while it was being copied; run the backup again.")
    os.chmod(target, stat.S_IREAD)                       # Read-only, so it is not edited by accident.
    return {"source": source, "backup": target, "sha256": digest, "result": "backed up and verified"}


def find_backup(sha256, vault_dir):
    if not sha256 or not os.path.isdir(vault_dir):
        return None
    for name in os.listdir(vault_dir):
        if f"__{sha256[:12]}" in name and sha256_file(os.path.join(vault_dir, name)) == sha256:
            return os.path.join(vault_dir, name)
    return None


def restore(backup_path, destination):
    """Copy a verified backup to a NEW destination (never over an existing file)."""
    digest = sha256_file(backup_path)
    publish(backup_path, destination, expected_sha256=digest)
    return {"backup": backup_path, "restored_to": destination, "sha256": digest}


def publish(staged_path, destination, expected_sha256=None):
    """Copy a finished file to its destination without ever overwriting, then verify the bytes.

    The destination is created exclusively ('xb'); if anything fails it is removed, so a half-written
    file is never left under the final name.
    """
    expected = expected_sha256 or sha256_file(staged_path)
    os.makedirs(os.path.dirname(os.path.abspath(destination)), exist_ok=True)
    try:
        with open(staged_path, "rb") as reader, open(destination, "xb") as writer:
            shutil.copyfileobj(reader, writer, CHUNK)
            writer.flush()
            os.fsync(writer.fileno())
    except FileExistsError:
        raise RuntimeError(f"{destination} already exists; it was not overwritten.") from None
    except BaseException:
        _remove_quietly(destination)
        raise
    if sha256_file(destination) != expected:
        _remove_quietly(destination)
        raise RuntimeError("Published file did not match the verified staged file; it was removed.")
    return destination


def _remove_quietly(path):
    try:
        os.remove(path)
    except OSError:
        pass


def readiness(paths, manifest_path=None, vault_dir=None):
    """Pre-presentation check: is each file intact, unchanged, local, unlocked and backed up?"""
    manifest = load_manifest(manifest_path) if manifest_path else {"files": {}}
    report = []
    for path in paths:
        check = compare(path, manifest, read_cloud_only=False)
        problems, notes = [], list(check["notes"])
        category = detect.STATUSES[check["status"]][0]
        if category == "damaged" or check["status"] in ("NOT_PDF", "MISSING", "LOCKED", "ACCESS_DENIED",
                                                         "CLOUD_ONLY", "UNREADABLE"):
            problems.append(f"{check['status']}: {detect.STATUSES[check['status']][2]}")
        if check["verdict"] == "CHANGED":
            problems.append("bytes differ from the baseline (confirm the change was intended)")
        if manifest_path and check["verdict"] == "NO_BASELINE":
            notes.append("no baseline recorded for this file")
        if vault_dir:
            if find_backup(check["sha256"], vault_dir):
                notes.append("verified backup of these exact bytes exists")
            else:
                problems.append("no backup of these exact bytes in the vault")
        if check["status"] == "PURVIEW_PROTECTED":
            notes.append("protected: bytes are intact, but opening needs a Purview-aware reader, sign-in and a "
                         "valid licence; open it once in Acrobat Reader on the presentation machine to confirm")
        report.append({"path": check["path"], "ready": not problems, "status": check["status"],
                       "problems": problems, "notes": notes})
    return report


def watch(path, seconds=300, interval=2.0, on_change=None):
    """Record every change in size, modified time, attributes or hash while you use the file.

    Use it while opening the PDF 2-3 times in Acrobat: if the bytes change, something wrote to the
    file (a sync client, a viewer save, another tool) and the log shows when.
    """
    path = os.fspath(path)
    events, last = [], None
    deadline = time.monotonic() + seconds
    while True:
        try:
            info = os.stat(path)
            state = (info.st_size, info.st_mtime_ns, getattr(info, "st_file_attributes", None))
        except OSError as exc:
            state = ("unavailable", type(exc).__name__, None)
        if state != last:
            digest = None
            if state[0] != "unavailable" and not ((state[2] or 0) & detect.CLOUD_ONLY_MASK):
                try:
                    digest = sha256_file(path)
                except OSError as exc:
                    digest = f"unreadable ({type(exc).__name__})"
            event = {"time": _now(), "size": state[0], "mtime_ns": state[1],
                     "attributes": detect.describe_attributes(state[2]) if isinstance(state[2], int) else None,
                     "sha256": digest, "first": last is None}
            events.append(event)
            if on_change:
                on_change(event)
            last = state
        if time.monotonic() >= deadline:
            break
        time.sleep(interval)
    return events
