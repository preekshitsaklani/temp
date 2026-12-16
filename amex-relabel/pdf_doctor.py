"""pdf_doctor: diagnose, protect and redact PDFs locally. Run it from your IDE (no shell needed).

Edit RUN_CONFIG below and press Run, or use the command line:  python pdf_doctor.py MODE PATH...

Modes
  diagnose   What state is each PDF in: damaged, access-blocked or fine? (read-only)
  reproduce  Read and parse the file N times and confirm the bytes never change. (read-only)
  watch      Log every change to the file while you open it in Acrobat 2-3 times. (read-only)
  baseline   Record known-good SHA-256 hashes in the manifest.
  verify     Compare files with their recorded hashes.
  backup     Byte-for-byte verified copy into the vault (protection is kept).
  readiness  Pre-presentation check: intact, unchanged, local, unlocked and backed up?
  perf       Time read/hash/parse and snapshot viewer, sync and antivirus processes.
  redact     Permanently redact readable PDFs with your own detector (the 'masker' setting).

This tool never decrypts Microsoft Purview content, never prints to a virtual printer and never sends
anything over the network. Reports contain file names, sizes and hashes, never document text.
"""

import argparse
import datetime
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from pdfguard import __version__, detect, integrity, perf, redact       # noqa: E402
from pdfguard.audit import AuditLog                                     # noqa: E402

RUN_CONFIG = {
    "mode": "diagnose",
    "paths": [r"C:\Users\YOU\Desktop\test.pdf"],      # Files or folders (folders: every .pdf inside).
    "recursive": False,
    "work_dir": r"%LOCALAPPDATA%\PdfGuard",          # Manifest, vault, staging, reports and audit log.
    "output_dir": "",                                # redact: where *_REDACTED.pdf goes ("" = next to source).
    "masker": "",                                    # redact: your detector as "module:function".
    "masker_path": "",                               # Folder containing that module, if not importable.
    "allow_image_pages": False,                      # redact: accept pages that are only images.
    "repeat": 5,                                     # reproduce: number of passes.
    "watch_seconds": 300, "watch_interval": 2,       # watch: duration and polling interval.
    "read_cloud_only": False,                        # Read online-only OneDrive files (starts a download).
}


def expand(value):
    return os.path.abspath(os.path.expandvars(os.path.expanduser(value)))


def pdf_paths(paths, recursive=False):
    found = []
    for raw in paths:
        path = expand(raw)
        if os.path.isdir(path):
            for root, dirs, files in os.walk(path):
                found.extend(os.path.join(root, f) for f in sorted(files) if f.lower().endswith(".pdf"))
                if not recursive:
                    break
        else:
            found.append(path)
    return found


def redacted_name(source, output_dir):
    stem, _ = os.path.splitext(os.path.basename(source))
    return os.path.join(output_dir or os.path.dirname(source), f"{stem}_REDACTED.pdf")


def run(config):
    work = expand(config.get("work_dir") or "%")
    if "%" in work:                                  # e.g. %LOCALAPPDATA% on a system that does not define it
        work = os.path.join(HERE, "pdfguard-work")
    manifest, vault = os.path.join(work, "baseline.json"), os.path.join(work, "vault")
    staging, reports = os.path.join(work, "staging"), os.path.join(work, "reports")
    audit = AuditLog(os.path.join(work, "audit.jsonl"))
    mode, files = config["mode"], pdf_paths(config["paths"], config.get("recursive"))
    cloud = bool(config.get("read_cloud_only"))
    if not files:
        print("No files given.")
        return 1
    results, exit_code = [], 0

    if mode == "diagnose":
        for path in files:
            finding = detect.diagnose(path, read_cloud_only=cloud)
            results.append(finding.as_dict())
            print(f"\n{path}\n  {finding.status} ({finding.category}): {finding.meaning}")
            for line in finding.evidence:
                print(f"    - {line}")
            if finding.pages is not None:
                print(f"    - pages: {finding.pages}")
            print(f"  What to do: {finding.advice}")
            exit_code |= finding.category != "ok"
    elif mode == "reproduce":
        for path in files:
            outcome = detect.repeated_open(path, int(config.get("repeat", 5)))
            results.append(outcome)
            print(f"\n{path}")
            for p in outcome["passes"]:
                print(f"  pass {p['pass']}: {p['status']:<20} {p['seconds']:>8}s  {p['sha256']}")
            print("  Bytes identical on every pass." if outcome["bytes_stable"] else
                  "  BYTES CHANGED between passes: another program is writing to this file.")
            exit_code |= not outcome["bytes_stable"]
    elif mode == "watch":
        path = files[0]
        print(f"Watching {path} for {config.get('watch_seconds', 300)}s. Open it in Acrobat now; "
              "every change is listed.")
        events = integrity.watch(path, float(config.get("watch_seconds", 300)), float(config.get("watch_interval", 2)),
                                 on_change=lambda e: print(f"  {e['time']} size={e['size']} sha256={e['sha256']} "
                                                           f"attrs={e['attributes']}"))
        changes = len(events) - 1
        print(f"{changes} change(s) seen." if changes else "No change to the file while watching.")
        results = events
    elif mode == "baseline":
        results = integrity.record_baseline(files, manifest, cloud)
        for r in results:
            print(f"{r['path']}: {r['status']} - {r['baseline']}")
        audit.write("baseline", files=[{"path": r["path"], "sha256": r["sha256"]} for r in results])
    elif mode == "verify":
        results = integrity.verify_baseline(manifest, files, cloud)
        for r in results:
            print(f"{r['path']}: {r['verdict']} (status {r['status']}) {'; '.join(r['notes'])}")
            exit_code |= r["verdict"] not in ("UNCHANGED",)
    elif mode == "backup":
        for path in files:
            try:
                r = integrity.backup(path, vault)
                print(f"{path}: {r['result']} -> {r['backup']}")
                audit.write("backup", source=path, backup=r["backup"], sha256=r["sha256"])
            except (OSError, RuntimeError) as exc:
                r = {"source": path, "error": str(exc)}
                print(f"{path}: BACKUP FAILED - {exc}")
                exit_code = 1
            results.append(r)
    elif mode == "readiness":
        results = integrity.readiness(files, manifest, vault)
        for r in results:
            print(f"\n{'READY    ' if r['ready'] else 'NOT READY'} {r['path']} ({r['status']})")
            for line in r["problems"]:
                print(f"    problem: {line}")
            for line in r["notes"]:
                print(f"    note: {line}")
            exit_code |= not r["ready"]
    elif mode == "perf":
        for path in files:
            r = perf.time_file(path)
            results.append(r)
            print(f"\n{path}  attributes: {', '.join(r['attributes']) or '-'}")
            print("  " + r.get("note", "") if r.get("note") else "", end="")
            for run_ in r["runs"]:
                print(f"  stat {run_['stat_s']}s  read+hash {run_['read_hash_s']}s  parse {run_.get('parse_s', '-')}s")
        procs = perf.process_snapshot()
        results.append({"processes": procs, "system": perf.system_snapshot(files[0])})
        print("\nProcesses:" if procs else "\nProcesses: none of the watched ones running (or psutil missing).")
        for p in procs:
            print(f"  {p['name']:<18} {p['role']:<40} cpu {p['cpu_percent']:>5}%  mem {p['memory_mb']} MB")
    elif mode == "redact":
        if config.get("masker_path"):
            sys.path.insert(0, expand(config["masker_path"]))
        out_dir = expand(config["output_dir"]) if config.get("output_dir") else ""
        for path in files:
            target = redacted_name(path, out_dir)
            try:
                r = redact.redact_pdf(path, target, config.get("masker"), staging_dir=staging,
                                      allow_image_pages=bool(config.get("allow_image_pages")), audit=audit)
                print(f"{path}\n  REDACTED -> {target}  ({r['redactions']} box(es) on {r['pages']} page(s))"
                      f"\n  {r['classification']}")
            except (redact.RedactionError, OSError, RuntimeError) as exc:
                r = {"source": path, "error": str(exc)}
                print(f"{path}\n  NOT REDACTED: {exc}")
                exit_code = 1
            results.append(r)
    else:
        print(f"Unknown mode {mode!r}.")
        return 1

    os.makedirs(reports, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    report_path = os.path.join(reports, f"{mode}-{stamp}.json")
    with open(report_path, "w", encoding="utf-8") as handle:
        json.dump({"tool": f"pdfguard {__version__}", "mode": mode, "results": results}, handle, indent=2,
                  default=str)
    print(f"\nReport: {report_path}")
    return int(bool(exit_code))


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if not argv:
        return run(dict(RUN_CONFIG))
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parser.add_argument("mode", choices=["diagnose", "reproduce", "watch", "baseline", "verify", "backup",
                                         "readiness", "perf", "redact"])
    parser.add_argument("paths", nargs="+")
    parser.add_argument("--recursive", action="store_true")
    parser.add_argument("--work-dir", default=RUN_CONFIG["work_dir"])
    parser.add_argument("--output-dir", default="")
    parser.add_argument("--masker", default="")
    parser.add_argument("--masker-path", default="")
    parser.add_argument("--allow-image-pages", action="store_true")
    parser.add_argument("--repeat", type=int, default=5)
    parser.add_argument("--watch-seconds", type=float, default=300)
    parser.add_argument("--watch-interval", type=float, default=2)
    parser.add_argument("--read-cloud-only", action="store_true")
    args = parser.parse_args(argv)
    return run({k.replace("-", "_"): v for k, v in vars(args).items()})


if __name__ == "__main__":
    sys.exit(main())
