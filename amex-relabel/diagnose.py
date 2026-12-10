"""Collect the exact environment and exception details for Excel and Word label automation.

Each step runs on its own and prints its full exception (type, HRESULT/winerror in
hex, Office's description and the traceback), so one failure does not hide the next.
Nothing is modified: files given with --file are opened read-only.

    python diagnose.py
    python diagnose.py --file "C:\\Work\\Book.xlsx" --file "C:\\Work\\Letter.docx" --file "C:\\Work\\Scan.pdf"
    python diagnose.py --probe-job-object     # Repeats the old tool's CreateJobObject call

Share the printed output (or logs\\diagnose_*.txt) with your IT or Purview team.
It contains no file content.
"""

from __future__ import annotations

import argparse
import faulthandler
import io
import logging
import os
from pathlib import Path
import platform
import struct
import sys
import traceback

import relabel

RESULTS = []


def step(title):
    def decorator(function):
        def run(*args, **kwargs):
            print(f"\n=== {title}")
            try:
                detail = function(*args, **kwargs)
                print(f"OK  {detail if detail is not None else ''}".rstrip())
                RESULTS.append((title, "OK"))
                return True
            except Exception as error:
                print(f"FAILED  {relabel.describe_exception(error)}")
                print("".join(traceback.format_exception(type(error), error, error.__traceback__)).rstrip())
                RESULTS.append((title, "FAILED"))
                return False
        return run
    return decorator


@step("Python interpreter")
def python_info():
    lines = [
        f"version={sys.version.split()[0]}",
        f"bits={struct.calcsize('P') * 8}",
        f"executable={sys.executable}",
        f"prefix={sys.prefix}",
        f"virtualenv={sys.prefix != getattr(sys, 'base_prefix', sys.prefix)}",
        f"microsoft_store_python={'WindowsApps' in sys.executable}",
        f"os={platform.platform()}",
    ]
    return "\n    " + "\n    ".join(lines)


@step("pywin32 modules")
def pywin32_info():
    from importlib import metadata

    try:
        version = metadata.version("pywin32")
    except metadata.PackageNotFoundError:
        version = "(no package metadata)"
    import pythoncom  # noqa: F401
    import pywintypes
    import win32api  # noqa: F401
    import win32com.client  # noqa: F401
    import win32process  # noqa: F401
    return f"pywin32={version}; pywintypes={pywintypes.__file__}"


@step("Job membership of this Python process (read-only)")
def job_membership():
    import win32api
    import win32job

    in_job = win32job.IsProcessInJob(win32api.GetCurrentProcess(), None)
    return f"IsProcessInJob={in_job} (True means the IDE or a security product runs Python inside a job)"


@step("Probe: CreateJobObject(None, None), as the old relabel.py did at line 185")
def probe_job_object():
    import win32job

    job = win32job.CreateJobObject(None, None)
    job.Close()
    return "CreateJobObject succeeded here. The new relabel.py no longer uses it."


def office_info(office_app, path, timeout):
    """Start a dedicated hidden Excel or Word, read its version and labeling support."""
    path = relabel.document_path(path) if path else None

    def task(app, backend):
        info = [f"{office_app.name} version={getattr(app, 'Version', '?')} build={getattr(app, 'Build', '?')}",
                f"PID={office_app.process_id(app, backend)}"]
        document = office_app.documents(app).Add()
        try:
            label = relabel.read_label(document, "A new blank file's label", required=False)
            info.append("SensitivityLabel API: available")
            info.append(f"New-file default label: {label.describe() if label else '(none)'}")
        finally:
            relabel.close_quietly(office_app, document)
            document = None
        if path:
            document = relabel.open_document(office_app, app, path, True, backend.missing)
            try:
                label = relabel.read_label(document, "The file's label", required=False)
                info.append(f"File label: {label.describe() if label else '(none)'}")
                info.append(f"File opened read-only: {document.ReadOnly}")
            finally:
                relabel.close_quietly(office_app, document)
                document = None
        return info

    lines = relabel.run_in_office(task, office_app, timeout)
    return "\n    " + "\n    ".join(lines)


excel_info = step("Excel automation: dedicated hidden Excel, version and labeling support")(office_info)
word_info = step("Word automation: dedicated hidden Word, version and labeling support")(office_info)


@step("File format and protection (read-only byte check)")
def file_state(path):
    import detect
    path = relabel.document_path(path)
    state = detect.identify(path)
    problem = detect.mismatch_message(state)
    return (f"{path}: {state.family}, protection={state.protection} ({state.detail})"
            + (f"\n    Problem: {problem}" if problem else ""))


@step("Masking libraries (optional): PII rules, masking.json, PyMuPDF for PDFs")
def masking_info():
    import pii_rules
    import sanitize
    rules = sanitize.load_rules()
    lines = [f"masking.json: {'found' if sanitize.DEFAULT_MASKING_CONFIG.is_file() else 'not found (built-in rules)'}",
             f"policies: {rules.policies}"]
    try:
        import pymupdf
        lines.append(f"PyMuPDF {pymupdf.__version__} (AGPL-3.0 or commercial license: check before deployment)")
    except ImportError:
        lines.append("PyMuPDF not installed: PDF redaction is unavailable (Office files are unaffected)")
    assert pii_rules.PiiRules().mask_text("a@example.com")[1] == {"EMAIL": 1}
    return "\n    " + "\n    ".join(lines)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--file", action="append",
                        help="Optional Excel, Word or PDF file to check read-only (repeatable)")
    parser.add_argument("--probe-job-object", action="store_true",
                        help="Repeat the old CreateJobObject call to capture its exact error")
    parser.add_argument("--timeout", type=int, default=120)
    args = parser.parse_args(argv)

    log_dir = relabel.setup_logging(console_level=logging.DEBUG)
    buffer = io.StringIO()

    class Tee(io.TextIOBase):
        def __init__(self, *streams):
            self.streams = streams

        def write(self, text):
            for stream in self.streams:
                stream.write(text)
            return len(text)

        def flush(self):
            for stream in self.streams:
                stream.flush()

    original_stdout = sys.stdout
    sys.stdout = Tee(original_stdout, buffer)
    try:
        faulthandler.enable(file=sys.stderr)  # Prints a native stack if Python itself crashes.
        python_info()
        if os.name != "nt":
            print("\nThis PC is not Windows: the Excel and Word checks were skipped.")
        else:
            if pywin32_info():
                job_membership()
                if args.probe_job_object:
                    probe_job_object()
                files = args.file or []  # Validated inside each step, so a bad path can't stop the run.
                excel_file = next((f for f in files if Path(f.strip('"')).suffix.lower() in relabel.EXCEL_FORMATS), None)
                word_file = next((f for f in files if Path(f.strip('"')).suffix.lower() in relabel.WORD_FORMATS), None)
                excel_info(relabel.EXCEL, excel_file, args.timeout)
                word_info(relabel.WORD, word_file, args.timeout)
        masking_info()
        for path in args.file or []:
            file_state(path)
        print("\n=== Summary")
        for title, status in RESULTS:
            print(f"{status:7} {title}")
    finally:
        sys.stdout = original_stdout
    report = Path(log_dir) / f"diagnose_{os.getpid()}.txt"
    report.write_text(buffer.getvalue(), encoding="utf-8")
    print(f"\nSaved to {report}")
    return 0 if all(status == "OK" for _, status in RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
