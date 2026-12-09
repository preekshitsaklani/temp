"""Save a verified AMEX Public copy of an AMEX Restricted workbook using desktop Excel.

The label change is made by Excel itself, through the documented Office object model
(Workbook.SensitivityLabel -> GetLabel / CreateLabelInfo / SetLabel), under the
Office identity that is signed in to Excel. Excel and Microsoft Purview enforce the
label policy: downgrade justification, usage rights and encryption. Nothing in this
script edits workbook XML, removes encryption itself or works around a policy.

The source workbook is never opened for writing. A staging copy is relabeled in a
dedicated hidden Excel instance, verified, and then published as
<name>_Public<ext>.

Run it from an IDE with the Run button (fill in RUN_CONFIG below or answer the
prompts), or from any Python console:

    python relabel.py inspect "C:\\Work\\Book.xlsx"
    python relabel.py relabel "C:\\Work\\Book.xlsx" --justification "Approved by ..."
"""

from __future__ import annotations

import argparse
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
import gc
import hashlib
import json
import logging
import os
from pathlib import Path
import shutil
import sys
import tempfile
import threading
import time
import traceback
import uuid


# ---------------------------------------------------------------------------
# IDE settings: used only when the script runs with no command-line arguments.
# Leave a value empty to be prompted for it.
# ---------------------------------------------------------------------------
RUN_CONFIG = {
    "mode": "",                    # "inspect" or "relabel"
    "path": "",                    # r"C:\Work\Your Restricted Workbook.xlsx"
    "justification": "",           # Shown in the Purview audit log for the downgrade
    "output_dir": "",              # Empty: next to the source workbook
    "timeout_seconds": 300,
    "allow_encrypted_output": False,
}

TOOL_VERSION = "2.0.0"
HERE = Path(__file__).resolve().parent
PROFILE = HERE / "labels.json"
LOG_DIR = HERE / "logs"
FORMATS = {".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm"}
OPENPYXL_FORMATS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
DEFAULT_TIMEOUT_SECONDS = 300
LABEL_CONFIRM_SECONDS = 30
QUIT_WAIT_SECONDS = 30
TERMINATE_JOIN_SECONDS = 30

MSO_ASSIGNMENT_METHOD_PRIVILEGED = 1   # The label was chosen by the user (not by default/auto).
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

ZIP_MAGIC = b"PK\x03\x04"                          # Unencrypted Office Open XML package
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"    # Compound file: encrypted (RMS/password) OOXML

log = logging.getLogger("relabel")


class RelabelError(Exception):
    """An expected failure with a message meant for the user."""


class ExcelError(RelabelError):
    """Excel or Windows reported an error. The message carries the codes."""


# ---------------------------------------------------------------------------
# Error description
# ---------------------------------------------------------------------------
HRESULT_HINTS = {
    0x80070005: "Access denied. Check that your account has rights to this workbook and label.",
    0x80020006: "Excel does not expose this member. Workbook.SensitivityLabel needs Microsoft 365 Apps "
                "with built-in sensitivity labeling (not the legacy AIP add-in).",
    0x80020009: "Excel raised an error. See the description.",
    0x800A03EC: "Excel rejected the operation: the file may be open elsewhere, protected, or blocked by policy.",
    0x800706BA: "Excel is no longer running: it was stopped after a timeout or it closed unexpectedly.",
    0x800706BE: "The call to Excel failed: Excel stopped or crashed during the call.",
    0x80010001: "Excel was busy and rejected the call. A hidden dialog may be waiting for input.",
    0x80080005: "Windows could not start Excel for automation (server execution failed).",
    0x80040154: "Excel is not registered for automation on this PC. Repair the Office installation.",
}
WINERROR_HINTS = {
    5: "Access is denied. An endpoint-security or application-control policy may block this operation.",
    32: "The file is in use by another process. Close it in Excel and retry.",
}


def _hex(code):
    return f"0x{code & 0xFFFFFFFF:08X}" if isinstance(code, int) else str(code)


def describe_exception(error):
    """Return a one-line description with every code pywin32 exposes."""
    kind = f"{type(error).__module__}.{type(error).__qualname__}"
    if hasattr(error, "hresult") and hasattr(error, "excepinfo"):  # pywintypes.com_error
        parts = [kind, f"hresult={_hex(error.hresult)}", f"message={getattr(error, 'strerror', None)!r}"]
        info = error.excepinfo or ()
        scode = None
        if len(info) >= 6:
            parts.append(f"source={info[1]!r}")
            parts.append(f"description={info[2]!r}")
            scode = info[5]
            parts.append(f"scode={_hex(scode)}")
        if getattr(error, "argerror", None) is not None:
            parts.append(f"argerror={error.argerror}")
        hint = None
        for code in (scode, error.hresult):
            if isinstance(code, int):
                hint = HRESULT_HINTS.get(code & 0xFFFFFFFF)
                if hint:
                    break
        return "; ".join(parts) + (f". Hint: {hint}" if hint else "")
    if hasattr(error, "winerror") and hasattr(error, "funcname"):  # pywintypes.error
        hint = WINERROR_HINTS.get(error.winerror)
        text = (f"{kind}; function={error.funcname}; winerror={error.winerror}; "
                f"message={getattr(error, 'strerror', None)!r}")
        return text + (f". Hint: {hint}" if hint else "")
    return f"{kind}: {error}"


def _clear_tracebacks(error):
    """Drop traceback frames (and the COM objects they reference) from an exception chain."""
    seen = set()
    while error is not None and id(error) not in seen:
        seen.add(id(error))
        error.__traceback__ = None
        error = error.__cause__ or error.__context__


# ---------------------------------------------------------------------------
# Labels and configuration
# ---------------------------------------------------------------------------
def required_guid(value, field, context):
    if value is None or not str(value).strip():
        raise RelabelError(f"{context} is missing {field}.")
    try:
        identifier = uuid.UUID(str(value).strip())
        if identifier.int == 0:
            raise ValueError
    except ValueError as error:
        raise RelabelError(f"{context} has an invalid {field}: {value!r}.") from error
    return str(identifier)


def _is_empty_guid(value):
    text = "" if value is None else str(value).strip()
    if not text:
        return True
    try:
        return uuid.UUID(text).int == 0
    except ValueError:
        return False


@dataclass(frozen=True)
class Label:
    name: str
    label_id: str
    site_id: str

    @classmethod
    def from_record(cls, record, context):
        if not isinstance(record, dict):
            raise RelabelError(f"{context} is missing.")
        name = record.get("name")
        return cls(
            name.strip() if isinstance(name, str) else "",
            required_guid(record.get("label_id"), "LabelId (label ID)", context),
            required_guid(record.get("site_id"), "SiteId (tenant ID)", context),
        )

    def matches(self, other):
        """Labels are compared by label ID and tenant ID only. Display names are not enforced."""
        return (self.label_id, self.site_id) == (other.label_id, other.site_id)

    def describe(self):
        return f"{self.name or '(no name returned)'} [label {self.label_id}, tenant {self.site_id}]"


def warn_if_name_differs(found, configured):
    if found.name and configured.name and found.name.casefold() != configured.name.casefold():
        log.warning("Label IDs match, but Excel shows the name %r while labels.json says %r. "
                    "Only the IDs are enforced.", found.name, configured.name)


def validate_profile(restricted, public):
    if restricted.site_id != public.site_id:
        raise RelabelError("The Restricted and Public labels must use the same tenant ID (site_id).")
    if restricted.label_id == public.label_id:
        raise RelabelError("The Restricted and Public labels must have different label IDs.")
    return restricted, public


def load_profile(path=None):
    path = Path(path) if path else PROFILE
    try:
        record = json.loads(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError as error:
        raise RelabelError(
            f"Label configuration file is missing: {path}. Copy labels.example.json to labels.json "
            "and fill in the GUIDs (run 'inspect' on a labeled workbook to read them)."
        ) from error
    except ValueError as error:
        raise RelabelError(f"Label configuration file is not valid JSON: {path}.") from error
    if not isinstance(record, dict):
        raise RelabelError(f"Expected a JSON object in {path}.")
    try:
        return validate_profile(
            Label.from_record(record.get("restricted"), "The Restricted label configuration"),
            Label.from_record(record.get("public"), "The Public label configuration"),
        )
    except RelabelError as error:
        raise RelabelError(f"Check {path}. {error}") from error


# ---------------------------------------------------------------------------
# File helpers (no Excel needed)
# ---------------------------------------------------------------------------
def workbook_path(value):
    path = Path(str(value).strip().strip('"')).expanduser().resolve()
    if path.suffix.lower() not in FORMATS or path.name.startswith("~$"):
        raise RelabelError("Enter an Excel file ending in .xlsx, .xlsm, .xlsb, .xltx, or .xltm.")
    if not path.is_file():
        raise RelabelError(f"Workbook does not exist: {path}")
    return path


def file_container(path):
    """'zip' = unencrypted OOXML package, 'ole' = encrypted container (RMS or password), else 'unknown'."""
    with open(path, "rb") as handle:
        head = handle.read(8)
    if head.startswith(ZIP_MAGIC):
        return "zip"
    if head == OLE_MAGIC:
        return "ole"
    return "unknown"


CONTAINER_TEXT = {
    "zip": "not encrypted (openpyxl and pandas can read it)",
    "ole": "encrypted container (Rights Management or password); openpyxl and pandas cannot read it",
    "unknown": "unrecognized file format",
}


def sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def default_staging_dir():
    base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    return Path(base) / "AmexRelabel" / "staging"


def publish(staging_file, destination):
    """Copy the verified file to its destination without ever overwriting an existing file."""
    try:
        with open(staging_file, "rb") as source, open(destination, "xb") as target:
            shutil.copyfileobj(source, target, 1024 * 1024)
    except FileExistsError as error:
        raise RelabelError(f"Output already exists: {destination}") from error
    except BaseException:
        Path(destination).unlink(missing_ok=True)
        raise
    shutil.copystat(staging_file, destination)
    if sha256(destination) != sha256(staging_file):
        Path(destination).unlink(missing_ok=True)
        raise RelabelError("The published copy does not match the verified file. Nothing was published.")


def check_openpyxl_can_read(path):
    """Optional proof that the downstream masking app can open the output."""
    if Path(path).suffix.lower() not in OPENPYXL_FORMATS:
        return "skipped (format not supported by openpyxl)"
    try:
        import openpyxl
    except ImportError:
        return "skipped (openpyxl not installed)"
    try:
        book = openpyxl.load_workbook(path, read_only=True)
        book.close()
        return "ok"
    except Exception as error:  # Report only; the label result is still valid.
        log.warning("openpyxl could not open the output: %s", describe_exception(error))
        return f"failed: {type(error).__name__}"


# ---------------------------------------------------------------------------
# Excel automation backend (pywin32). Isolated so tests can supply a fake.
# ---------------------------------------------------------------------------
class Win32Backend:
    """Only the pywin32 calls this tool needs: no job objects, no process enumeration."""

    def __init__(self):
        try:
            import pythoncom
            import win32api
            import win32con
            import win32event
            import win32process
            from win32com.client import DispatchEx
        except ImportError as error:
            raise RelabelError(
                f"pywin32 is not installed for this Python interpreter ({sys.executable}). "
                "Install it into the same interpreter your IDE runs (see README)."
            ) from error
        self._pythoncom = pythoncom
        self._win32api = win32api
        self._win32con = win32con
        self._win32event = win32event
        self._win32process = win32process
        self._dispatch_ex = DispatchEx
        self.missing = pythoncom.Missing

    def initialize(self):
        self._pythoncom.CoInitialize()  # STA on this (dedicated) thread

    def uninitialize(self):
        self._pythoncom.CoUninitialize()

    def start_excel(self):
        return self._dispatch_ex("Excel.Application")

    def process_id(self, excel):
        return self._win32process.GetWindowThreadProcessId(excel.Hwnd)[1]

    def pump(self):
        self._pythoncom.PumpWaitingMessages()

    def terminate(self, pid):
        handle = self._win32api.OpenProcess(self._win32con.PROCESS_TERMINATE, False, pid)
        try:
            self._win32api.TerminateProcess(handle, 1)
        finally:
            handle.Close()

    def wait_for_exit(self, pid, seconds):
        try:
            handle = self._win32api.OpenProcess(self._win32con.SYNCHRONIZE, False, pid)
        except Exception:
            return True  # The process no longer exists.
        try:
            result = self._win32event.WaitForSingleObject(handle, int(seconds * 1000))
            return result == self._win32event.WAIT_OBJECT_0
        finally:
            handle.Close()


def configure_excel(excel):
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE  # No macros run.
    for name, value in (("ScreenUpdating", False), ("EnableEvents", False), ("AskToUpdateLinks", False)):
        try:
            setattr(excel, name, value)
        except Exception as error:
            log.debug("Could not set Excel.%s: %s", name, describe_exception(error))


def close_quietly(book):
    """Close without saving. A failure here must not hide the original error."""
    if book is None:
        return
    try:
        book.Close(False)
    except Exception as error:
        log.warning("Excel could not close a workbook cleanly: %s", describe_exception(error))


def run_in_excel(task, timeout=DEFAULT_TIMEOUT_SECONDS, backend_factory=Win32Backend):
    """Run task(excel, backend) in a dedicated STA thread with a dedicated hidden Excel.

    If the task does not finish in time (for example, a hidden dialog), only the
    Excel process this function started is stopped.
    """
    backend = backend_factory()
    state = {"pid": None, "result": None, "error": None, "traceback": None}

    def worker():
        excel = None
        dedicated = False
        backend.initialize()
        try:
            excel = backend.start_excel()
            if excel.Workbooks.Count != 0 or excel.Visible:
                raise RelabelError(
                    "Automation connected to an Excel window that is already in use. "
                    "Close all Excel windows and retry."
                )
            dedicated = True
            state["pid"] = backend.process_id(excel)
            log.debug("Started background Excel, PID %s.", state["pid"])
            configure_excel(excel)
            state["result"] = task(excel, backend)
        except BaseException as error:
            state["traceback"] = traceback.format_exc()
            state["error"] = error
            _clear_tracebacks(error)
        finally:
            if excel is not None and dedicated:
                try:
                    for index in range(excel.Workbooks.Count, 0, -1):
                        close_quietly(excel.Workbooks(index))
                    excel.Quit()
                except Exception as error:
                    log.warning("Excel did not quit cleanly: %s", describe_exception(error))
            excel = None
            gc.collect()  # Release COM references on this thread before CoUninitialize.
            backend.uninitialize()

    thread = threading.Thread(target=worker, name="excel-sta", daemon=True)
    thread.start()
    thread.join(timeout)
    if thread.is_alive():
        pid = state["pid"]
        if pid:
            log.error("Excel did not finish within %s seconds. Stopping background Excel (PID %s).", timeout, pid)
            try:
                backend.terminate(pid)
            except Exception as error:
                log.error("Could not stop background Excel: %s", describe_exception(error))
        thread.join(TERMINATE_JOIN_SECONDS)
        raise RelabelError(
            f"Excel did not finish within {timeout} seconds, so its background instance was stopped. "
            "Open the workbook in desktop Excel to check for sign-in, permission or label prompts."
        )
    error = state["error"]
    if error is not None:
        log.debug("Excel thread traceback:\n%s", state["traceback"])
        if isinstance(error, RelabelError):
            raise error
        log.error("Unexpected error in the Excel thread:\n%s", state["traceback"])
        raise ExcelError(describe_exception(error))
    pid = state["pid"]
    if pid and not backend.wait_for_exit(pid, QUIT_WAIT_SECONDS):
        log.warning("Background Excel (PID %s) is still running %s seconds after Quit.", pid, QUIT_WAIT_SECONDS)
    return state["result"]


# ---------------------------------------------------------------------------
# Excel operations (run inside the Excel thread)
# ---------------------------------------------------------------------------
def open_workbook(excel, path, read_only, missing):
    try:
        return excel.Workbooks.Open(
            str(path),    # Filename
            0,            # UpdateLinks: never
            read_only,    # ReadOnly
            missing,      # Format
            "",           # Password: fail instead of prompting
            "",           # WriteResPassword
            True,         # IgnoreReadOnlyRecommended
            missing,      # Origin
            missing,      # Delimiter
            True,         # Editable (open templates as templates)
        )
    except Exception as error:
        raise ExcelError(
            "Excel could not open the workbook. Check that your signed-in Office account can open it "
            f"in desktop Excel. {describe_exception(error)}"
        ) from error


def read_label(book, context, required=True):
    try:
        info = book.SensitivityLabel.GetLabel()
    except Exception as error:
        raise ExcelError(f"Excel could not read the sensitivity label. {describe_exception(error)}") from error
    label_id = getattr(info, "LabelId", None) if info is not None else None
    if info is None or _is_empty_guid(label_id):
        if required:
            raise RelabelError(f"{context}: the workbook has no sensitivity label.")
        return None
    return Label.from_record(
        {"name": getattr(info, "LabelName", None), "label_id": label_id, "site_id": getattr(info, "SiteId", None)},
        context,
    )


def apply_label(book, target, justification):
    try:
        sensitivity = book.SensitivityLabel
        info = sensitivity.CreateLabelInfo()
        info.AssignmentMethod = MSO_ASSIGNMENT_METHOD_PRIVILEGED
        info.IsEnabled = True
        info.LabelId = target.label_id
        info.LabelName = target.name
        info.SiteId = target.site_id
        info.Justification = justification
        sensitivity.SetLabel(info, info)  # Context is returned with the LabelChanged event.
    except Exception as error:
        raise ExcelError(
            "Excel did not accept the Public label. Your Purview label policy, your usage rights, or "
            f"the label's publication to your account may not allow this change. {describe_exception(error)}"
        ) from error


def wait_for_label(book, expected, pump, seconds):
    deadline = time.monotonic() + seconds
    while True:
        current = read_label(book, "The label after the change request", required=False)
        if current is not None and current.matches(expected):
            return current
        if time.monotonic() >= deadline:
            shown = current.describe() if current else "no label"
            raise RelabelError(f"Excel did not confirm the Public label within {seconds} seconds (it reports {shown}).")
        pump()
        time.sleep(0.25)


def inspect_task(path):
    def task(excel, backend):
        book = open_workbook(excel, path, True, backend.missing)
        try:
            label = read_label(book, "The workbook's sensitivity label", required=False)
        finally:
            close_quietly(book)
            book = None
        return {"label": asdict(label) if label else None}
    return task


def relabel_task(staging_file, restricted, public, justification):
    def task(excel, backend):
        book = open_workbook(excel, staging_file, False, backend.missing)
        try:
            if book.ReadOnly:
                raise RelabelError("Excel opened the staging copy read-only. Check your permissions for this workbook.")
            before = read_label(book, "The source workbook's sensitivity label")
            if before.matches(public):
                raise RelabelError("The workbook already has the Public label. Nothing to do.")
            if not before.matches(restricted):
                raise RelabelError(
                    f"Expected the configured Restricted label, but Excel reports {before.describe()}. "
                    "Check labels.json or run 'inspect'."
                )
            warn_if_name_differs(before, restricted)
            log.info("Requesting label change in Excel: %s -> %s", before.describe(), public.describe())
            apply_label(book, public, justification)
            wait_for_label(book, public, backend.pump, LABEL_CONFIRM_SECONDS)
            book.Save()
            if not book.Saved:
                raise RelabelError("Excel did not confirm that the workbook was saved.")
        finally:
            close_quietly(book)
            book = None

        book = open_workbook(excel, staging_file, True, backend.missing)
        try:
            after = read_label(book, "The reopened copy's sensitivity label")
        finally:
            close_quietly(book)
            book = None
        if not after.matches(public):
            raise RelabelError(f"After saving and reopening, Excel reports {after.describe()}, not the Public label.")
        warn_if_name_differs(after, public)
        return {"before": asdict(before), "after": asdict(after)}
    return task


# ---------------------------------------------------------------------------
# Pipeline
# ---------------------------------------------------------------------------
def inspect(source, timeout=DEFAULT_TIMEOUT_SECONDS, run_excel=run_in_excel):
    container = file_container(source)
    result = run_excel(inspect_task(str(source)), timeout)
    label = Label.from_record(result["label"], "The workbook's label") if result.get("label") else None
    return {"path": str(source), "label": asdict(label) if label else None, "container": container}


def relabel(source, restricted, public, justification, *, output_dir=None, staging_dir=None,
            timeout=DEFAULT_TIMEOUT_SECONDS, allow_encrypted_output=False, run_excel=run_in_excel):
    """Relabel a staging copy, verify it, and publish <stem>_Public<ext>. Returns an audit report."""
    justification = (justification or "").strip()
    if not justification:
        raise RelabelError("Enter the justification for the label change.")
    output_dir = Path(output_dir) if output_dir else source.parent
    if not output_dir.is_dir():
        raise RelabelError(f"Output folder does not exist: {output_dir}")
    destination = output_dir / f"{source.stem}_Public{source.suffix}"
    if os.path.lexists(destination):
        raise RelabelError(f"Output already exists: {destination}")

    started = datetime.now(timezone.utc)
    source_hash = sha256(source)
    source_container = file_container(source)
    staging_dir = Path(staging_dir) if staging_dir else default_staging_dir()
    staging_dir.mkdir(parents=True, exist_ok=True)
    staging_file = staging_dir / f"relabel-{uuid.uuid4().hex}{source.suffix}"
    source_changed = False
    try:
        shutil.copy2(source, staging_file)
        log.info("Staging copy: %s", staging_file)
        result = run_excel(relabel_task(str(staging_file), restricted, public, justification), timeout)
        before = Label.from_record(result.get("before"), "The label before the change")
        after = Label.from_record(result.get("after"), "The saved copy's label")
        if not after.matches(public) or not staging_file.is_file():
            raise RelabelError("The saved copy did not verify as the configured Public label.")

        output_container = file_container(staging_file)
        if output_container != "zip":
            message = (
                f"Excel applied the Public label, but the saved file is still an {CONTAINER_TEXT[output_container]}. "
                "Either the Public label applies encryption, or your account lacks the right to remove "
                "encryption (Full Control/OWNER). Ask your Purview administrator."
            )
            if not allow_encrypted_output:
                raise RelabelError(message + " Nothing was published.")
            log.warning(message)
            readable = "skipped (file is encrypted)"
        else:
            readable = check_openpyxl_can_read(staging_file)

        publish(staging_file, destination)
        log.info("Published: %s", destination)
    finally:
        try:
            staging_file.unlink(missing_ok=True)
        except OSError as error:
            log.error("Could not delete the staging copy %s: %s", staging_file, error)
        source_changed = sha256(source) != source_hash
        if source_changed:
            log.critical("The source workbook changed during processing: %s", source)

    if source_changed:
        raise RelabelError(f"The source workbook changed during processing: {source}. Review it before use.")
    return {
        "tool_version": TOOL_VERSION,
        "started_utc": started.isoformat(),
        "finished_utc": datetime.now(timezone.utc).isoformat(),
        "user": os.environ.get("USERNAME") or os.environ.get("USER") or "",
        "source": str(source),
        "source_sha256": source_hash,
        "source_container": source_container,
        "source_unchanged": True,
        "output": str(destination),
        "output_sha256": sha256(destination),
        "output_container": output_container,
        "openpyxl_check": readable,
        "label_before": asdict(before),
        "label_after": asdict(after),
        "justification": justification,
    }


def write_report(report, log_dir=None):
    folder = Path(log_dir) if log_dir else LOG_DIR / "reports"
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    path = folder / f"relabel-{stamp}-{uuid.uuid4().hex[:8]}.json"
    path.write_text(json.dumps(report, indent=2), encoding="utf-8")
    return path


# ---------------------------------------------------------------------------
# Command line / IDE entry point
# ---------------------------------------------------------------------------
def setup_logging(log_dir=None, console_level=logging.INFO):
    folder = Path(log_dir) if log_dir else LOG_DIR
    folder.mkdir(parents=True, exist_ok=True)
    for handler in list(log.handlers):  # Re-running in an IDE console must not duplicate output.
        log.removeHandler(handler)
        handler.close()
    log.setLevel(logging.DEBUG)
    log.propagate = False
    file_handler = logging.FileHandler(folder / f"relabel_{datetime.now():%Y%m%d}.log", encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s [%(threadName)s] %(message)s"))
    console = logging.StreamHandler(sys.stderr)
    console.setLevel(console_level)
    console.setFormatter(logging.Formatter("%(levelname)s: %(message)s"))
    log.addHandler(file_handler)
    log.addHandler(console)
    return folder


def require_windows():
    if os.name != "nt":
        raise RelabelError("This tool needs Windows with desktop Excel (Microsoft 365 Apps).")


def build_parser():
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    commands = parser.add_subparsers(dest="mode")
    inspect_cmd = commands.add_parser("inspect", help="Show a workbook's label and encryption state (read-only)")
    inspect_cmd.add_argument("path")
    inspect_cmd.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT_SECONDS)
    relabel_cmd = commands.add_parser("relabel", help="Save a verified Public copy of a Restricted workbook")
    relabel_cmd.add_argument("path")
    relabel_cmd.add_argument("--justification")
    relabel_cmd.add_argument("--output-dir")
    relabel_cmd.add_argument("--staging-dir")
    relabel_cmd.add_argument("--config", help="Path to labels.json (default: next to this script)")
    relabel_cmd.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT_SECONDS)
    relabel_cmd.add_argument("--allow-encrypted-output", action="store_true",
                             help="Publish even if the Public copy is still encrypted")
    parser.add_argument("--debug", action="store_true", help="Show debug messages on the console")
    return parser


def _legacy_argv(argv):
    """Accept the previous forms: 'relabel.py --inspect PATH' and 'relabel.py PATH'."""
    if argv and argv[0] == "--inspect":
        return ["inspect", *argv[1:]]
    if argv and argv[0] not in {"inspect", "relabel", "-h", "--help", "--debug"} and not argv[0].startswith("-"):
        return ["relabel", *argv]
    return argv


def _args_from_run_config():
    mode = (RUN_CONFIG.get("mode") or input("Mode (inspect/relabel): ")).strip().lower()
    if mode not in {"inspect", "relabel"}:
        raise RelabelError("Mode must be 'inspect' or 'relabel'.")
    return argparse.Namespace(
        mode=mode,
        path=RUN_CONFIG.get("path") or input("Workbook path: "),
        justification=RUN_CONFIG.get("justification") or None,
        output_dir=RUN_CONFIG.get("output_dir") or None,
        staging_dir=None,
        config=None,
        timeout=int(RUN_CONFIG.get("timeout_seconds") or DEFAULT_TIMEOUT_SECONDS),
        allow_encrypted_output=bool(RUN_CONFIG.get("allow_encrypted_output")),
        debug=False,
    )


def main(argv=None):
    argv = sys.argv[1:] if argv is None else list(argv)
    try:
        args = build_parser().parse_args(_legacy_argv(argv)) if argv else None
        setup_logging(console_level=logging.DEBUG if args and args.debug else logging.INFO)
        if args is None or args.mode is None:
            args = _args_from_run_config()
        require_windows()
        source = workbook_path(args.path)
        if args.mode == "inspect":
            report = inspect(source, timeout=args.timeout)
            label = report["label"]
            print(f"Workbook:   {source}")
            if label:
                print(f"Label name: {label['name'] or '(Excel did not supply a name)'}")
                print(f"Label ID:   {label['label_id']}")
                print(f"Tenant ID:  {label['site_id']}")
            else:
                print("Label:      (no sensitivity label)")
            print(f"File state: {CONTAINER_TEXT[report['container']]}")
            return 0

        restricted, public = load_profile(args.config)
        justification = args.justification or input("Justification for the label change: ")
        print("Relabeling a staging copy in background Excel...", flush=True)
        report = relabel(
            source, restricted, public, justification,
            output_dir=args.output_dir, staging_dir=args.staging_dir, timeout=args.timeout,
            allow_encrypted_output=args.allow_encrypted_output,
        )
        report_path = write_report(report)
        print(f"Verified label: {Label(**report['label_after']).describe()}")
        print(f"File state:     {CONTAINER_TEXT[report['output_container']]}")
        print(f"Saved:          {report['output']}")
        print(f"Audit report:   {report_path}")
        print("Reminder: this copy is unencrypted and still contains PII until your masking app has run.")
        return 0
    except (RelabelError, OSError, EOFError) as error:
        log.error("Failed: %s", error or "Input was closed.")
        log.debug("Details:\n%s", traceback.format_exc())
        return 1
    except KeyboardInterrupt:
        log.error("Canceled.")
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
