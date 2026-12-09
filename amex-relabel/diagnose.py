"""Collect the exact environment and exception details for Excel label automation.

Each step runs on its own and prints its full exception (type, HRESULT/winerror in
hex, Excel's description and the traceback), so one failure does not hide the next.
Nothing is modified: a workbook given with --workbook is opened read-only.

    python diagnose.py
    python diagnose.py --workbook "C:\\Work\\Book.xlsx"
    python diagnose.py --probe-job-object     # Repeats the old tool's CreateJobObject call

Share the printed output (or logs\\diagnose_*.txt) with your IT or Purview team.
It contains no workbook content.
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


@step("Excel automation: start a dedicated hidden Excel, read version and labeling support")
def excel_info(workbook, timeout):
    workbook = relabel.workbook_path(workbook) if workbook else None

    def task(excel, backend):
        info = [
            f"Excel version={excel.Version} build={excel.Build}",
            f"OperatingSystem={excel.OperatingSystem}",
            f"PID={backend.process_id(excel)}",
        ]
        book = excel.Workbooks.Add()
        try:
            label = relabel.read_label(book, "A new blank workbook's label", required=False)
            info.append("SensitivityLabel API: available")
            info.append(f"New-workbook default label: {label.describe() if label else '(none)'}")
        finally:
            relabel.close_quietly(book)
            book = None
        if workbook:
            book = relabel.open_workbook(excel, workbook, True, backend.missing)
            try:
                label = relabel.read_label(book, "The workbook's label", required=False)
                info.append(f"Workbook label: {label.describe() if label else '(none)'}")
                info.append(f"Workbook opened read-only: {book.ReadOnly}")
            finally:
                relabel.close_quietly(book)
                book = None
        return info

    lines = relabel.run_in_excel(task, timeout)
    return "\n    " + "\n    ".join(lines)


@step("Workbook file state (first 8 bytes only)")
def workbook_state(workbook):
    path = relabel.workbook_path(workbook)
    return f"{path}: {relabel.CONTAINER_TEXT[relabel.file_container(path)]}"


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--workbook", help="Optional workbook to open read-only")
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
            print("\nThis PC is not Windows: the Excel checks were skipped.")
        else:
            if pywin32_info():
                job_membership()
                if args.probe_job_object:
                    probe_job_object()
                excel_info(args.workbook, args.timeout)
        if args.workbook:
            workbook_state(args.workbook)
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
