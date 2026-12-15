"""Save verified AMEX Public copies of AMEX Restricted Excel and Word files.

Excel and Word make the label change themselves, through the documented Office
object model (Workbook/Document.SensitivityLabel -> GetLabel / CreateLabelInfo /
SetLabel), under the Office identity signed in on this PC. Excel, Word and
Microsoft Purview enforce the label policy: downgrade justification, usage rights
and encryption. Nothing in this script edits file XML, removes encryption itself or
works around a policy.

PDFs: Microsoft provides no Office COM or Python API to change an existing PDF's
label. Instead, Word or Excel saves the relabeled Public copy as <name>_SB.pdf
(ExportAsFixedFormat, Office's own PDF export), and the tool checks which label ID the
new PDF names before publishing it. By default this is
done when a PDF with the same name sits next to the Word/Excel file (the PDF was made
from it); "pdf_copies" / --pdf-copies can make a PDF for every relabeled file, or none.
A PDF without its Word/Excel original is listed for a manual step (PDF_GUIDANCE).

Source files are never opened for writing. A staging copy is relabeled in a
dedicated hidden Excel or Word instance, verified, and published as
<name>_SB<ext> (the ending is set by "output_suffix" / --output-suffix).

A .zip file can be given instead of a file or folder: it is extracted into a new
folder next to it, and every Excel, Word and PDF file inside (subfolders and
nested .zip files included) is processed. Excel or Word is chosen per file, and
only files that have the AMEX Restricted label are changed.

Run it from an IDE with the Run button (fill in RUN_CONFIG below or answer the
prompts), or from any Python console:

    python relabel.py inspect "C:\\Work\\Book.xlsx" "C:\\Work\\Letter.docx" "C:\\Work\\Scan.pdf"
    python relabel.py inspect "C:\\Work\\Folder"
    python relabel.py relabel "C:\\Work\\Folder" --justification "Approved by ..."
    python relabel.py relabel "C:\\Work\\Batch.zip" --justification "Approved by ..."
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
import re
from pathlib import Path
import shutil
import sys
import tempfile
import threading
import time
import traceback
import uuid
import zipfile
import zlib


# ---------------------------------------------------------------------------
# IDE settings: used only when the script runs with no command-line arguments.
# Leave a value empty to be prompted for it.
# ---------------------------------------------------------------------------
RUN_CONFIG = {
    "mode": "",                    # "inspect" or "relabel"
    "paths": [],                   # Files, folders and/or .zip files, e.g. [r"C:\Work\Book.xlsx", r"C:\Work\Batch.zip"]
    "recursive": False,            # Include subfolders of the folders above
    "justification": "",           # Shown in the Purview audit log for the downgrade
    "target": "public",            # Label for Restricted files: "public" or "internal" (if configured)
    "output_dir": "",              # Empty: next to each source file
    "output_suffix": "_SB",        # Added to the file name: Book.xlsx -> Book_SB.xlsx
    "pdf_copies": "matching",      # Also save the Public copy as <name>_SB.pdf (made by Word/Excel):
                                   #   "matching": when a PDF with the same name is next to the Word/Excel file
                                   #   "all": for every relabeled file      "none": never
    "timeout_seconds": 300,        # Per file
    "allow_encrypted_output": False,
}

TOOL_VERSION = "2.3.0"
HERE = Path(__file__).resolve().parent
PROFILE = HERE / "labels.json"
LOG_DIR = HERE / "logs"
EXCEL_FORMATS = frozenset({".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm"})
WORD_FORMATS = frozenset({".docx", ".docm", ".dotx", ".dotm"})
PDF_FORMATS = frozenset({".pdf"})
FORMATS = EXCEL_FORMATS | WORD_FORMATS | PDF_FORMATS
LEGACY_FORMATS = {".xls": ".xlsx", ".xlt": ".xltx", ".doc": ".docx", ".dot": ".dotx"}
DEFAULT_OUTPUT_SUFFIX = "_SB"
# File names ending like this are outputs of earlier runs and are not picked up again from folders.
OUTPUT_SUFFIXES = ("_SB", "_Public", "_Internal", "_Masked")
ZIP_MAX_FILES = 10_000             # Limits for a .zip input (and the .zip files inside it, together).
ZIP_MAX_BYTES = 4 * 1024 ** 3
ZIP_MAX_DEPTH = 3                  # .zip inside .zip inside .zip
ZIP_SKIPPED_NAMES = frozenset({".DS_Store", "Thumbs.db", "desktop.ini"})
PDF_COPIES = ("matching", "all", "none")
PDF_SCAN_MAX_BYTES = 512 * 1024 * 1024   # Larger PDFs: only the uncompressed bytes are searched for label IDs.
DEFAULT_TIMEOUT_SECONDS = 300
LABEL_CONFIRM_SECONDS = 30
QUIT_WAIT_SECONDS = 30
TERMINATE_JOIN_SECONDS = 30

MSO_ASSIGNMENT_METHOD_PRIVILEGED = 1   # The label was chosen by the user (not by default/auto).
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
WD_EXPORT_FORMAT_PDF = 17              # Word: Document.ExportAsFixedFormat constants
WD_EXPORT_OPTIMIZE_FOR_PRINT = 0
WD_EXPORT_ALL_DOCUMENT = 0
WD_EXPORT_DOCUMENT_CONTENT = 0
WD_EXPORT_CREATE_NO_BOOKMARKS = 0
XL_TYPE_PDF = 0                        # Excel: Workbook.ExportAsFixedFormat constants
XL_QUALITY_STANDARD = 0

ZIP_MAGIC = b"PK\x03\x04"                          # Unencrypted Office Open XML package
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"    # Compound file: encrypted (RMS/password) Office file
PDF_MAGIC = b"%PDF-"
PDF_IRM_MARKER = b"MicrosoftIRMServices"           # Security handler of Purview/RMS-protected PDFs
PDF_ENCRYPT_MARKER = b"/Encrypt"

PDF_GUIDANCE = (
    "PDFs marked MANUAL were not changed. Microsoft provides no Office COM or Python API to change the "
    "label of an existing PDF, and editing the PDF directly would bypass Purview. Supported ways:\n"
    "  1. Easiest: put the Word or Excel file the PDF was made from next to it, with the same name "
    "(Report.pdf + Report.docx), and run this tool again. It relabels the Word/Excel file and has Word/Excel "
    "save the Public copy as Report_SB.pdf.\n"
    "  2. File Explorer: if IT installed the Microsoft Purview Information Protection client, right-click "
    "the PDF(s) and use its sensitivity labeling option (several PDFs can be selected at once).\n"
    "  3. SharePoint/OneDrive in the browser, if your tenant enabled PDF labeling: open the PDF and use "
    "Sensitivity.\n"
    "Afterwards, run 'inspect' on the PDF to confirm it is no longer protected."
)

log = logging.getLogger("relabel")


class RelabelError(Exception):
    """An expected failure with a message meant for the user."""


class ZipTooLarge(RelabelError):
    """A .zip input (with the .zip files inside it) is over the extraction limits."""


class AlreadyMaskable(RelabelError):
    """The file already has a label the masking app can process (e.g. Public or Internal). Nothing to do."""


class OfficeError(RelabelError):
    """Excel, Word or Windows reported an error. The message carries the codes."""


ExcelError = OfficeError  # Name used by version 2.0.


# ---------------------------------------------------------------------------
# Error description
# ---------------------------------------------------------------------------
HRESULT_HINTS = {
    0x80070005: "Access denied. Check that your account has rights to this file and label.",
    0x80020006: "Office does not expose this member. SensitivityLabel needs Microsoft 365 Apps "
                "with built-in sensitivity labeling (not the legacy AIP add-in).",
    0x80020009: "Office raised an error. See the description.",
    0x800A03EC: "Excel rejected the operation: the file may be open elsewhere, protected, or blocked by policy.",
    0x800706BA: "The Office app is no longer running: it was stopped after a timeout or it closed unexpectedly.",
    0x800706BE: "The call to the Office app failed: it stopped or crashed during the call.",
    0x80010001: "The Office app was busy and rejected the call. A hidden dialog may be waiting for input.",
    0x80080005: "Windows could not start the Office app for automation (server execution failed).",
    0x80040154: "The Office app is not registered for automation on this PC. Repair the Office installation.",
}
WINERROR_HINTS = {
    5: "Access is denied. An endpoint-security or application-control policy may block this operation.",
    32: "The file is in use by another process. Close it and retry.",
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
    other_label_ids: tuple = ()  # Optional extra IDs that also count as this label (recognition only).

    @classmethod
    def from_record(cls, record, context):
        if not isinstance(record, dict):
            raise RelabelError(f"{context} is missing.")
        name = record.get("name")
        others = record.get("other_label_ids") or ()
        if isinstance(others, str) or not isinstance(others, (list, tuple)):
            raise RelabelError(f"{context}: other_label_ids must be a list of GUIDs.")
        return cls(
            name.strip() if isinstance(name, str) else "",
            required_guid(record.get("label_id"), "LabelId (label ID)", context),
            required_guid(record.get("site_id"), "SiteId (tenant ID)", context),
            tuple(required_guid(value, "other_label_ids entry", context) for value in others),
        )

    @property
    def ids(self):
        return {self.label_id, *self.other_label_ids}

    def matches(self, other):
        """Labels are compared by label ID(s) and tenant ID only. Display names are not enforced."""
        return self.site_id == other.site_id and bool(self.ids & other.ids)

    def describe(self):
        return f"{self.name or '(no name returned)'} [label {self.label_id}, tenant {self.site_id}]"


def warn_if_name_differs(found, configured):
    if found.name and configured.name and found.name.casefold() != configured.name.casefold():
        log.warning("Label IDs match, but Office shows the name %r while labels.json says %r. "
                    "Only the IDs are enforced.", found.name, configured.name)


def validate_profile(restricted, public, internal=None):
    labels = [("Restricted", restricted), ("Public", public)] + ([("Internal", internal)] if internal else [])
    if len({label.site_id for _, label in labels}) != 1:
        raise RelabelError("The " + ", ".join(n for n, _ in labels) +
                           " labels must use the same tenant ID (site_id).")
    for index, (name, label) in enumerate(labels):
        for other_name, other in labels[index + 1:]:
            if label.ids & other.ids:
                raise RelabelError(f"The {name} and {other_name} labels must have different label IDs.")
    return restricted, public


# Labels whose files the downstream masking app can already read: no relabel is needed for them.
MASKABLE_KINDS = ("internal", "public")


@dataclass(frozen=True)
class LabelSet:
    """The configured labels. They share one tenant ID; each has its own label ID."""
    restricted: Label
    public: Label
    internal: Label = None

    def items(self):
        pairs = [("restricted", self.restricted), ("internal", self.internal), ("public", self.public)]
        return [(kind, label) for kind, label in pairs if label is not None]

    def kind_of(self, label):
        """'restricted' | 'internal' | 'public' for a label read from a file, or None if it isn't configured."""
        if label is None:
            return None
        for kind, configured in self.items():
            if label.matches(configured):
                return kind
        return None

    def get(self, kind):
        label = dict(self.items()).get(kind)
        if label is None:
            raise RelabelError(f"The {kind.capitalize()} label is not configured in labels.json.")
        return label

    def maskable(self):
        return [label for kind, label in self.items() if kind in MASKABLE_KINDS]


def _optional_label(record, context):
    """The Internal label is optional: missing or still a placeholder means not configured."""
    if record is None:
        return None
    if isinstance(record, dict) and str(record.get("label_id", "")).startswith("REPLACE"):
        log.info("%s still has placeholder GUIDs; it is ignored.", context)
        return None
    return Label.from_record(record, context)


def load_labels(path=None):
    """Read labels.json: restricted and public (required), internal (optional)."""
    path = Path(path) if path else PROFILE
    try:
        record = json.loads(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError as error:
        raise RelabelError(
            f"Label configuration file is missing: {path}. Copy labels.example.json to labels.json "
            "and fill in the GUIDs (run 'inspect' on a labeled Excel or Word file to read them)."
        ) from error
    except ValueError as error:
        raise RelabelError(f"Label configuration file is not valid JSON: {path}.") from error
    if not isinstance(record, dict):
        raise RelabelError(f"Expected a JSON object in {path}.")
    try:
        restricted = Label.from_record(record.get("restricted"), "The Restricted label configuration")
        public = Label.from_record(record.get("public"), "The Public label configuration")
        internal = _optional_label(record.get("internal"), "The Internal label configuration")
        validate_profile(restricted, public, internal)
        return LabelSet(restricted, public, internal)
    except RelabelError as error:
        raise RelabelError(f"Check {path}. {error}") from error


def load_profile(path=None):
    """Version 2 interface: (restricted, public)."""
    labels = load_labels(path)
    return labels.restricted, labels.public


# ---------------------------------------------------------------------------
# File helpers (no Office needed)
# ---------------------------------------------------------------------------
def check_output_suffix(value):
    """The text added to output file names (default _SB). Must be usable in a Windows file name."""
    suffix = DEFAULT_OUTPUT_SUFFIX if value is None else str(value)
    bad = set('<>:"/\\|?*') & set(suffix)
    if not suffix.strip() or bad or suffix.endswith(".") or any(ord(c) < 32 for c in suffix):
        raise RelabelError(f"The output suffix {value!r} can't be used in a file name "
                           f"(it must not be empty or contain {' '.join(sorted(bad)) or 'control characters'}).")
    return suffix


def document_path(value):
    path = Path(str(value).strip().strip('"')).expanduser().resolve()
    suffix = path.suffix.lower()
    if suffix in LEGACY_FORMATS:
        raise RelabelError(f"{path.name}: legacy {suffix} files can't carry built-in sensitivity labels. "
                           f"Save it as {LEGACY_FORMATS[suffix]} in Office first.")
    if not path.exists():
        raise RelabelError(f"File or folder does not exist: {path}")
    if suffix not in FORMATS or path.name.startswith("~$"):
        raise RelabelError(f"{path.name}: supported files are Excel ({', '.join(sorted(EXCEL_FORMATS))}), "
                           f"Word ({', '.join(sorted(WORD_FORMATS))}), PDF and .zip.")
    if not path.is_file():
        raise RelabelError(f"Not a file: {path}")
    return path


workbook_path = document_path  # Name used by version 2.0.


def _documents_in(folder, recursive, errors):
    """Supported files in a folder. Legacy .xls/.doc files are reported in `errors`."""
    pattern = "**/*" if recursive else "*"
    found = []
    for p in sorted(folder.glob(pattern)):
        if not p.is_file() or p.name.startswith("~$"):
            continue
        suffix = p.suffix.lower()
        if suffix in LEGACY_FORMATS:
            errors[str(p)] = (f"{p.name}: legacy {suffix} files can't carry built-in sensitivity labels. "
                              f"Save it as {LEGACY_FORMATS[suffix]} in Office first.")
        elif suffix in FORMATS and not p.stem.endswith(OUTPUT_SUFFIXES):  # Skip outputs of earlier runs.
            found.append(p.resolve())
    return found


def expand_paths(values, recursive=False):
    """Files are used as given (validation errors are reported per file); folders expand to supported
    files; a .zip is extracted to a new folder next to it and all of its files are used (subfolders too).

    Returns (paths, errors) where errors maps a given value to its message.
    """
    paths, errors = [], {}
    for value in values:
        raw = Path(str(value).strip().strip('"')).expanduser()
        if raw.suffix.lower() == ".zip":
            if not raw.is_file():
                errors[str(value)] = f"File does not exist: {raw.resolve()}"
                continue
            try:
                folder, problems = extract_zip(raw)
            except (RelabelError, OSError) as error:
                errors[str(value)] = f"{raw.name}: {error}"
                continue
            for entry, message in problems.items():
                errors[f"{raw.name}/{entry}"] = f"{raw.name}: {entry}: {message}"
            found = _documents_in(folder, True, errors)
            log.info("Extracted %s to %s: %d Excel, Word or PDF file(s) found.", raw.name, folder, len(found))
            if not found:
                errors[str(value)] = f"No Excel, Word or PDF files in {raw.name} (extracted to {folder})"
            paths.extend(found)
            continue
        if raw.is_dir():
            found = _documents_in(raw, recursive, errors)
            if not found:
                errors[str(value)] = f"No Excel, Word or PDF files in folder: {raw.resolve()}"
            paths.extend(found)
            continue
        try:
            paths.append(document_path(value))
        except RelabelError as error:
            errors[str(value)] = str(error)
    unique = list(dict.fromkeys(paths))
    return unique, errors


def _new_folder_for(zip_path):
    """A folder that doesn't exist yet, next to the zip: 'Batch', else 'Batch (2)', 'Batch (3)', ..."""
    base = zip_path.parent / (zip_path.stem.strip() or "extracted")
    for number in range(1, 1000):
        folder = base if number == 1 else base.with_name(f"{base.name} ({number})")
        try:
            folder.mkdir()
            return folder
        except FileExistsError:
            continue
    raise RelabelError(f"Could not create a new folder for {zip_path.name} in {zip_path.parent}")


def _safe_member_path(folder, name):
    """The extraction path of a zip entry, or None if the name would leave the folder."""
    name = name.replace("\\", "/")
    parts = [part for part in name.split("/") if part not in ("", ".")]
    if not parts or name.startswith("/") or ":" in name or ".." in parts:
        return None
    target = folder.joinpath(*parts).resolve()
    root = folder.resolve()
    if target == root or root not in target.parents:
        return None
    return target


def extract_zip(zip_path, *, _depth=0, _budget=None):
    """Extract a .zip into a new folder next to it (nested .zip files too, up to ZIP_MAX_DEPTH levels).

    The zip itself is only read. Entries that would land outside the folder, links and password-protected
    entries are not extracted; existing files are never overwritten. Returns (folder, problems) where
    problems maps an entry name to the reason it was not extracted. Raises RelabelError if the zip is
    damaged or too large; the new folder is then removed again.
    """
    zip_path = Path(zip_path).resolve()
    budget = _budget if _budget is not None else {"files": 0, "bytes": 0}
    problems = {}
    try:
        archive = zipfile.ZipFile(zip_path)
    except zipfile.BadZipFile:
        raise RelabelError("not a valid .zip file (or it is damaged).") from None
    folder = None
    try:
        with archive:
            folder = _new_folder_for(zip_path)
            nested = []
            for info in archive.infolist():
                name = info.filename
                if info.is_dir() or name.startswith("__MACOSX/") or Path(name).name in ZIP_SKIPPED_NAMES:
                    continue
                if (info.external_attr >> 16) & 0o170000 == 0o120000:
                    problems[name] = "links are not extracted"
                    continue
                if info.flag_bits & 0x1:
                    problems[name] = ("password-protected in the zip. Extract it yourself with the password, "
                                      "then give the folder to this tool.")
                    continue
                target = _safe_member_path(folder, name)
                if target is None:
                    problems[name] = "the name points outside the extraction folder; not extracted"
                    continue
                budget["files"] += 1
                if budget["files"] > ZIP_MAX_FILES:
                    raise ZipTooLarge(f"more than {ZIP_MAX_FILES} files; extract it yourself and give the folder.")
                target.parent.mkdir(parents=True, exist_ok=True)
                try:
                    with archive.open(info) as source, open(target, "xb") as destination:
                        while True:
                            chunk = source.read(1024 * 1024)
                            if not chunk:
                                break
                            budget["bytes"] += len(chunk)
                            if budget["bytes"] > ZIP_MAX_BYTES:
                                raise ZipTooLarge(f"more than {ZIP_MAX_BYTES // 1024 ** 3} GB when extracted; "
                                                   "extract it yourself and give the folder.")
                            destination.write(chunk)
                except FileExistsError:
                    problems[name] = "the zip has this file twice; only the first one was extracted"
                    continue
                except OSError as error:
                    target.unlink(missing_ok=True)
                    problems[name] = f"could not be extracted ({error.strerror or error})"
                    continue
                if target.suffix.lower() == ".zip":
                    nested.append(target)
        for inner in nested:
            entry = str(inner.relative_to(folder))
            if _depth + 1 > ZIP_MAX_DEPTH:
                problems[entry] = f"zip files nested more than {ZIP_MAX_DEPTH} levels deep are not extracted"
                continue
            try:
                _, inner_problems = extract_zip(inner, _depth=_depth + 1, _budget=budget)
            except ZipTooLarge:
                raise
            except RelabelError as error:
                problems[entry] = str(error)
                continue
            for inner_entry, message in inner_problems.items():
                problems[f"{entry}/{inner_entry}"] = message
    except zipfile.BadZipFile as error:
        if folder is not None:
            shutil.rmtree(folder, ignore_errors=True)
        raise RelabelError(f"the .zip file is damaged ({error}).") from None
    except BaseException:
        if folder is not None:
            shutil.rmtree(folder, ignore_errors=True)
        raise
    return folder, problems


def file_container(path):
    """Protection state from the file's first bytes (and, for PDFs, a read-only scan).

    'zip'  Office file, not encrypted         'ole' Office file in an encrypted container
    'pdf'  PDF, not encrypted                 'pdf-protected' PDF protected by Purview/RMS
    'pdf-encrypted' PDF with other encryption (e.g. a password)      'unknown'
    """
    with open(path, "rb") as handle:
        head = handle.read(8)
    if head.startswith(ZIP_MAGIC):
        return "zip"
    if head == OLE_MAGIC:
        return "ole"
    if head.startswith(PDF_MAGIC):
        return pdf_protection(path)
    return "unknown"


def pdf_protection(path, chunk_size=1024 * 1024):
    """Look for the protection markers in the raw PDF bytes. Nothing is decrypted or changed."""
    overlap = max(len(PDF_IRM_MARKER), len(PDF_ENCRYPT_MARKER)) - 1
    encrypted = False
    tail = b""
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(chunk_size), b""):
            window = tail + block
            if PDF_IRM_MARKER in window:
                return "pdf-protected"
            encrypted = encrypted or PDF_ENCRYPT_MARKER in window
            tail = window[-overlap:]
    return "pdf-encrypted" if encrypted else "pdf"


LABEL_ID_PATTERN = re.compile(rb"MSIP_Label_([0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12})_")
PDF_STREAM_PATTERN = re.compile(rb"(?<!end)stream\r?\n")   # Start of a stream's data (not "endstream").


def pdf_label_ids(path):
    """Sensitivity label IDs named in a PDF's metadata (MSIP_Label_<id>_... entries). Read-only.

    Office writes the label of a labeled document into the PDF it saves. The entries can be plain text
    or inside compressed (Flate) streams, so both are searched. Returns a set of lowercase IDs.
    """
    with open(path, "rb") as handle:
        data = handle.read(PDF_SCAN_MAX_BYTES + 1)
    found = {m.group(1).decode("ascii").lower() for m in LABEL_ID_PATTERN.finditer(data)}
    if len(data) > PDF_SCAN_MAX_BYTES:
        return found
    for match in PDF_STREAM_PATTERN.finditer(data):
        end = data.find(b"endstream", match.end())
        if end < 0:
            break
        try:
            inflated = zlib.decompressobj().decompress(data[match.end():end], 64 * 1024 * 1024)
        except zlib.error:
            continue
        found.update(m.group(1).decode("ascii").lower() for m in LABEL_ID_PATTERN.finditer(inflated))
    return found


CONTAINER_TEXT = {
    "zip": "not encrypted (Python libraries such as openpyxl and python-docx can read it)",
    "ole": "encrypted container (Rights Management or password); Python libraries cannot read it",
    "pdf": "PDF, not encrypted (PDF libraries can read it)",
    "pdf-protected": "PDF protected by Microsoft Purview / Rights Management; PDF libraries cannot read it",
    "pdf-encrypted": "PDF with encryption (for example a password); PDF libraries may not read it",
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


def check_python_can_read(path):
    """Optional proof that the downstream masking app can open the output."""
    suffix = Path(path).suffix.lower()
    try:
        if suffix in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
            import openpyxl
            book = openpyxl.load_workbook(path, read_only=True)
            book.close()
            return "ok (openpyxl)"
        if suffix == ".docx":
            import docx
            docx.Document(str(path))
            return "ok (python-docx)"
    except ImportError:
        return "skipped (library not installed)"
    except Exception as error:  # Report only; the label result is still valid.
        log.warning("A Python library could not open the output: %s", describe_exception(error))
        return f"failed: {type(error).__name__}"
    return "skipped (no check for this format)"


# ---------------------------------------------------------------------------
# Office applications. Both share Office's SensitivityLabel object.
# ---------------------------------------------------------------------------
class ExcelApp:
    name = "Excel"
    progid = "Excel.Application"
    formats = EXCEL_FORMATS

    def documents(self, app):
        return app.Workbooks

    def configure(self, app):
        app.Visible = False
        app.DisplayAlerts = False
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE  # No macros run.
        _set_optional(app, (("ScreenUpdating", False), ("EnableEvents", False), ("AskToUpdateLinks", False)))

    def process_id(self, app, backend):
        return backend.pid_from_hwnd(app.Hwnd)

    def open(self, app, path, read_only, missing):
        return app.Workbooks.Open(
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

    def export_pdf(self, document, path, missing):
        document.ExportAsFixedFormat(
            XL_TYPE_PDF,          # Type
            str(path),            # Filename
            XL_QUALITY_STANDARD,  # Quality
            True,                 # IncludeDocProperties. Excel's method has no KeepIRM: the PDF's label is checked
            False,                # IgnorePrintAreas
            missing,              # From
            missing,              # To
            False,                # OpenAfterPublish
        )

    def close(self, document):
        document.Close(False)

    def quit(self, app):
        app.Quit()


class WordApp:
    name = "Word"
    progid = "Word.Application"
    formats = WORD_FORMATS
    WINDOW_CLASS = "OpusApp"   # Word's main window class
    ALERTS_NONE = 0            # wdAlertsNone
    DO_NOT_SAVE = 0            # wdDoNotSaveChanges

    def documents(self, app):
        return app.Documents

    def configure(self, app):
        app.Visible = False
        app.DisplayAlerts = self.ALERTS_NONE
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE  # No macros run.
        _set_optional(app, (("ScreenUpdating", False),))
        try:
            app.Options.UpdateLinksAtOpen = False
            app.Options.ConfirmConversions = False
        except Exception as error:
            log.debug("Could not set Word options: %s", describe_exception(error))

    def process_id(self, app, backend):
        # Word's Application has no Hwnd: give the hidden window a unique caption and look it up.
        caption = f"amex-relabel-{uuid.uuid4().hex}"
        app.Caption = caption
        return backend.pid_from_window(self.WINDOW_CLASS, caption)

    def open(self, app, path, read_only, missing):
        return app.Documents.Open(
            str(path),    # FileName
            False,        # ConfirmConversions
            read_only,    # ReadOnly
            False,        # AddToRecentFiles
            "",           # PasswordDocument: fail instead of prompting
            "",           # PasswordTemplate
            False,        # Revert
            "",           # WritePasswordDocument
            "",           # WritePasswordTemplate
            0,            # Format: wdOpenFormatAuto
            missing,      # Encoding
            False,        # Visible
            False,        # OpenAndRepair
            missing,      # DocumentDirection
            True,         # NoEncodingDialog
        )

    def export_pdf(self, document, path, missing):
        document.ExportAsFixedFormat(
            str(path),                      # OutputFileName
            WD_EXPORT_FORMAT_PDF,           # ExportFormat
            False,                          # OpenAfterExport
            WD_EXPORT_OPTIMIZE_FOR_PRINT,   # OptimizeFor
            WD_EXPORT_ALL_DOCUMENT,         # Range
            1,                              # From
            1,                              # To
            WD_EXPORT_DOCUMENT_CONTENT,     # Item: the document, without comment or tracked-change markup
            True,                           # IncludeDocProps (the label is carried with the document properties)
            True,                           # KeepIRM: for PDF, also copies the label (documented by Microsoft)
            WD_EXPORT_CREATE_NO_BOOKMARKS,  # CreateBookmarks
            True,                           # DocStructureTags
            True,                           # BitmapMissingFonts
            False,                          # UseISO19005_1 (PDF/A)
        )

    def close(self, document):
        document.Close(self.DO_NOT_SAVE)

    def quit(self, app):
        app.Quit(self.DO_NOT_SAVE)


EXCEL = ExcelApp()
WORD = WordApp()


def office_app_for(path):
    suffix = Path(path).suffix.lower()
    if suffix in EXCEL_FORMATS:
        return EXCEL
    if suffix in WORD_FORMATS:
        return WORD
    if suffix in PDF_FORMATS:
        raise RelabelError(PDF_GUIDANCE)
    raise RelabelError(f"Unsupported file type: {Path(path).name}")


def _set_optional(app, settings):
    for name, value in settings:
        try:
            setattr(app, name, value)
        except Exception as error:
            log.debug("Could not set %s: %s", name, describe_exception(error))


# ---------------------------------------------------------------------------
# Automation backend (pywin32). Isolated so tests can supply a fake.
# ---------------------------------------------------------------------------
class Win32Backend:
    """Only the pywin32 calls this tool needs: no job objects, no process enumeration."""

    def __init__(self):
        try:
            import pythoncom
            import win32api
            import win32con
            import win32event
            import win32gui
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
        self._win32gui = win32gui
        self._win32process = win32process
        self._dispatch_ex = DispatchEx
        self.missing = pythoncom.Missing

    def initialize(self):
        self._pythoncom.CoInitialize()  # STA on this (dedicated) thread

    def uninitialize(self):
        self._pythoncom.CoUninitialize()

    def start(self, progid):
        return self._dispatch_ex(progid)

    def pid_from_hwnd(self, hwnd):
        return self._win32process.GetWindowThreadProcessId(hwnd)[1]

    def pid_from_window(self, window_class, caption, attempts=20):
        for _ in range(attempts):
            try:
                hwnd = self._win32gui.FindWindow(window_class, caption)
            except Exception:
                hwnd = 0
            if hwnd:
                return self.pid_from_hwnd(hwnd)
            time.sleep(0.1)
        return None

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


def close_quietly(office_app, document):
    """Close without saving. A failure here must not hide the original error."""
    if document is None:
        return
    try:
        office_app.close(document)
    except Exception as error:
        log.warning("%s could not close a file cleanly: %s", office_app.name, describe_exception(error))


def run_in_office(task, office_app=EXCEL, timeout=DEFAULT_TIMEOUT_SECONDS, backend_factory=Win32Backend):
    """Run task(app, backend) in a dedicated STA thread with a dedicated hidden Excel or Word.

    If the task does not finish in time (for example, a hidden dialog), only the
    Office process this function started is stopped.
    """
    backend = backend_factory()
    state = {"pid": None, "result": None, "error": None, "traceback": None}

    def worker():
        app = None
        dedicated = False
        backend.initialize()
        try:
            app = backend.start(office_app.progid)
            if office_app.documents(app).Count != 0 or app.Visible:
                raise RelabelError(
                    f"Automation connected to a {office_app.name} window that is already in use. "
                    f"Close all {office_app.name} windows and retry."
                )
            dedicated = True
            try:
                state["pid"] = office_app.process_id(app, backend)
            except Exception as error:
                log.debug("Could not read the %s process ID: %s", office_app.name, describe_exception(error))
            if state["pid"]:
                log.debug("Started background %s, PID %s.", office_app.name, state["pid"])
            else:
                log.warning("Could not identify the background %s process; a timeout cannot stop it.",
                            office_app.name)
            office_app.configure(app)
            state["result"] = task(app, backend)
        except BaseException as error:
            state["traceback"] = traceback.format_exc()
            state["error"] = error
            _clear_tracebacks(error)
        finally:
            if app is not None and dedicated:
                try:
                    documents = office_app.documents(app)
                    for index in range(documents.Count, 0, -1):
                        close_quietly(office_app, documents(index))
                    documents = None
                    office_app.quit(app)
                except Exception as error:
                    log.warning("%s did not quit cleanly: %s", office_app.name, describe_exception(error))
            app = None
            gc.collect()  # Release COM references on this thread before CoUninitialize.
            backend.uninitialize()

    thread = threading.Thread(target=worker, name=f"{office_app.name.lower()}-sta", daemon=True)
    thread.start()
    thread.join(timeout)
    if thread.is_alive():
        pid = state["pid"]
        if pid:
            log.error("%s did not finish within %s seconds. Stopping background %s (PID %s).",
                      office_app.name, timeout, office_app.name, pid)
            try:
                backend.terminate(pid)
            except Exception as error:
                log.error("Could not stop background %s: %s", office_app.name, describe_exception(error))
        thread.join(TERMINATE_JOIN_SECONDS)
        stopped = "its background instance was stopped" if pid else \
            f"close the hidden {office_app.name} process in Task Manager if it is still running"
        raise RelabelError(
            f"{office_app.name} did not finish within {timeout} seconds, so {stopped}. "
            f"Open the file in desktop {office_app.name} to check for sign-in, permission or label prompts."
        )
    error = state["error"]
    if error is not None:
        log.debug("%s thread traceback:\n%s", office_app.name, state["traceback"])
        if isinstance(error, RelabelError):
            raise error
        log.error("Unexpected error in the %s thread:\n%s", office_app.name, state["traceback"])
        raise OfficeError(describe_exception(error))
    pid = state["pid"]
    if pid and not backend.wait_for_exit(pid, QUIT_WAIT_SECONDS):
        log.warning("Background %s (PID %s) is still running %s seconds after Quit.",
                    office_app.name, pid, QUIT_WAIT_SECONDS)
    return state["result"]


def run_in_excel(task, timeout=DEFAULT_TIMEOUT_SECONDS, backend_factory=Win32Backend):
    """Version 2.0 entry point, kept for compatibility."""
    return run_in_office(task, EXCEL, timeout, backend_factory)


# ---------------------------------------------------------------------------
# Office operations (run inside the Office thread)
# ---------------------------------------------------------------------------
def open_document(office_app, app, path, read_only, missing):
    try:
        return office_app.open(app, path, read_only, missing)
    except Exception as error:
        raise OfficeError(
            f"{office_app.name} could not open the file. Check that your signed-in Office account can open "
            f"it in desktop {office_app.name}. {describe_exception(error)}"
        ) from error


def read_label(document, context, required=True):
    try:
        info = document.SensitivityLabel.GetLabel()
    except Exception as error:
        raise OfficeError(f"Office could not read the sensitivity label. {describe_exception(error)}") from error
    label_id = getattr(info, "LabelId", None) if info is not None else None
    if info is None or _is_empty_guid(label_id):
        if required:
            raise RelabelError(f"{context}: the file has no sensitivity label.")
        return None
    return Label.from_record(
        {"name": getattr(info, "LabelName", None), "label_id": label_id, "site_id": getattr(info, "SiteId", None)},
        context,
    )


def apply_label(document, target, justification):
    try:
        sensitivity = document.SensitivityLabel
        info = sensitivity.CreateLabelInfo()
        info.AssignmentMethod = MSO_ASSIGNMENT_METHOD_PRIVILEGED
        info.IsEnabled = True
        info.LabelId = target.label_id
        info.LabelName = target.name
        info.SiteId = target.site_id
        info.Justification = justification
        sensitivity.SetLabel(info, info)  # Context is returned with the LabelChanged event.
    except Exception as error:
        raise OfficeError(
            "Office did not accept the Public label. Your Purview label policy, your usage rights, or "
            f"the label's publication to your account may not allow this change. {describe_exception(error)}"
        ) from error


def wait_for_label(document, expected, pump, seconds):
    deadline = time.monotonic() + seconds
    while True:
        current = read_label(document, "The label after the change request", required=False)
        if current is not None and current.matches(expected):
            return current
        if time.monotonic() >= deadline:
            shown = current.describe() if current else "no label"
            raise RelabelError(f"Office did not confirm the Public label within {seconds} seconds (it reports {shown}).")
        pump()
        time.sleep(0.25)


def inspect_task(office_app, path):
    def task(app, backend):
        document = open_document(office_app, app, path, True, backend.missing)
        try:
            label = read_label(document, "The file's sensitivity label", required=False)
        finally:
            close_quietly(office_app, document)
            document = None
        return {"label": asdict(label) if label else None}
    return task


def relabel_task(office_app, staging_file, restricted, public, justification, maskable=(), pdf_path=None):
    def task(app, backend):
        document = open_document(office_app, app, staging_file, False, backend.missing)
        try:
            if document.ReadOnly:
                raise RelabelError(f"{office_app.name} opened the staging copy read-only. "
                                   "Check your permissions for this file.")
            before = read_label(document, "The source file's sensitivity label")
            if before.matches(public):
                raise AlreadyMaskable(f"The file already has the {public.name or 'target'} label. Nothing to do.")
            for label in maskable:
                if before.matches(label):
                    raise AlreadyMaskable(f"The file has the {label.name or 'configured'} label, which your masking "
                                          "app can already process. No copy was made.")
            if not before.matches(restricted):
                raise RelabelError(
                    f"Expected the configured Restricted label, but {office_app.name} reports {before.describe()}. "
                    "Check labels.json or run 'inspect'."
                )
            warn_if_name_differs(before, restricted)
            log.info("Requesting label change in %s: %s -> %s", office_app.name, before.describe(), public.describe())
            apply_label(document, public, justification)
            wait_for_label(document, public, backend.pump, LABEL_CONFIRM_SECONDS)
            document.Save()
            if not document.Saved:
                raise RelabelError(f"{office_app.name} did not confirm that the file was saved.")
        finally:
            close_quietly(office_app, document)
            document = None

        document = open_document(office_app, app, staging_file, True, backend.missing)
        pdf_error = None
        try:
            after = read_label(document, "The reopened copy's sensitivity label")
            if pdf_path and after.matches(public):
                # Only the verified Public copy is saved as PDF. A failure here costs the PDF, not the copy.
                try:
                    office_app.export_pdf(document, pdf_path, backend.missing)
                except Exception as error:
                    pdf_error = f"{office_app.name} could not save the Public copy as PDF. {describe_exception(error)}"
                    log.error("%s", pdf_error)
        finally:
            close_quietly(office_app, document)
            document = None
        if not after.matches(public):
            raise RelabelError(f"After saving and reopening, {office_app.name} reports {after.describe()}, "
                               "not the Public label.")
        warn_if_name_differs(after, public)
        return {"before": asdict(before), "after": asdict(after), "pdf_error": pdf_error}
    return task


def preflight_task(office_app):
    """Office part of the preflight: the app starts and its documents expose SensitivityLabel."""
    def task(app, backend):
        version = str(getattr(app, "Version", "") or "unknown")
        document = office_app.documents(app).Add()   # A new blank file, closed without saving.
        try:
            read_label(document, f"A new blank {office_app.name} file's label", required=False)
        finally:
            close_quietly(office_app, document)
            document = None
        return {"version": version}
    return task


def preflight(office_apps, timeout=DEFAULT_TIMEOUT_SECONDS, run_office=run_in_office):
    """Before any file is copied: check pywin32 and that each Office app needed starts and supports labeling.

    One clear error here replaces the same failure on every file. Raises RelabelError; returns {app: version}.
    """
    versions = {}
    for office_app in office_apps:
        try:
            result = run_office(preflight_task(office_app), office_app, timeout)
        except RelabelError as error:
            raise RelabelError(f"Checked before processing any file: {office_app.name} can't be used for "
                               f"sensitivity labels. {error}") from error
        versions[office_app.name] = result["version"]
        log.info("%s %s: sensitivity label API available.", office_app.name, result["version"])
    return versions


# ---------------------------------------------------------------------------
# Pipeline (one file)
# ---------------------------------------------------------------------------
def inspect(source, timeout=DEFAULT_TIMEOUT_SECONDS, run_office=run_in_office):
    container = file_container(source)
    if source.suffix.lower() in PDF_FORMATS:
        report = {"path": str(source), "type": "PDF", "label": None, "label_readable": False,
                  "container": container}
        if container == "pdf":
            report["pdf_label_ids"] = sorted(pdf_label_ids(source))
        return report
    office_app = office_app_for(source)
    result = run_office(inspect_task(office_app, str(source)), office_app, timeout)
    label = Label.from_record(result["label"], "The file's label") if result.get("label") else None
    return {"path": str(source), "type": office_app.name, "label": asdict(label) if label else None,
            "label_readable": True, "container": container}


def relabel(source, restricted, public, justification, *, output_dir=None, staging_dir=None,
            timeout=DEFAULT_TIMEOUT_SECONDS, allow_encrypted_output=False, run_office=run_in_office,
            maskable=(), output_suffix=DEFAULT_OUTPUT_SUFFIX, pdf_copy=False):
    """Relabel a staging copy to `public` (the target label), verify it, and publish <stem><suffix><ext>.

    With pdf_copy, Word/Excel also saves the verified copy as <stem><suffix>.pdf. A PDF problem doesn't stop
    the Office copy: it is recorded in report["pdf"]. Files that already have the target label or one of the
    `maskable` labels raise AlreadyMaskable. Returns an audit report.
    """
    office_app = office_app_for(source)  # Raises with guidance for PDFs.
    justification = (justification or "").strip()
    if not justification:
        raise RelabelError("Enter the justification for the label change.")
    output_dir = Path(output_dir) if output_dir else source.parent
    if not output_dir.is_dir():
        raise RelabelError(f"Output folder does not exist: {output_dir}")
    destination = output_dir / f"{source.stem}{check_output_suffix(output_suffix)}{source.suffix}"
    if os.path.lexists(destination):
        raise RelabelError(f"Output already exists: {destination}")
    pdf_report = None
    pdf_destination = destination.with_suffix(".pdf") if pdf_copy else None
    if pdf_destination and os.path.lexists(pdf_destination):
        pdf_report = {"status": "failed", "output": None,
                      "message": f"PDF not made: {pdf_destination.name} already exists."}
        pdf_destination = None

    started = datetime.now(timezone.utc)
    source_hash = sha256(source)
    source_container = file_container(source)
    staging_dir = Path(staging_dir) if staging_dir else default_staging_dir()
    staging_dir.mkdir(parents=True, exist_ok=True)
    staging_file = staging_dir / f"relabel-{uuid.uuid4().hex}{source.suffix}"
    staging_pdf = staging_file.with_suffix(".pdf") if pdf_destination else None
    source_changed = False
    try:
        shutil.copy2(source, staging_file)
        log.info("Staging copy: %s", staging_file)
        task = relabel_task(office_app, str(staging_file), restricted, public, justification, tuple(maskable),
                            str(staging_pdf) if staging_pdf else None)
        result = run_office(task, office_app, timeout)
        before = Label.from_record(result.get("before"), "The label before the change")
        after = Label.from_record(result.get("after"), "The saved copy's label")
        if not after.matches(public) or not staging_file.is_file():
            raise RelabelError("The saved copy did not verify as the configured Public label.")

        output_container = file_container(staging_file)
        if output_container != "zip":
            message = (
                f"{office_app.name} applied the Public label, but the saved file is still an "
                f"{CONTAINER_TEXT[output_container]}. Either the Public label applies encryption, or your "
                "account lacks the right to remove encryption (Full Control/OWNER). Ask your Purview administrator."
            )
            if not allow_encrypted_output:
                raise RelabelError(message + " Nothing was published.")
            log.warning(message)
            readable = "skipped (file is encrypted)"
        else:
            readable = check_python_can_read(staging_file)

        publish(staging_file, destination)
        log.info("Published: %s", destination)
        if staging_pdf:
            pdf_report = finish_pdf(staging_pdf, pdf_destination, result.get("pdf_error"), public,
                                    restricted.ids, allow_encrypted_output)
    finally:
        for path in (staging_file, staging_pdf):
            if path is None:
                continue
            try:
                path.unlink(missing_ok=True)
            except OSError as error:
                log.error("Could not delete the staging copy %s: %s", path, error)
        source_changed = sha256(source) != source_hash
        if source_changed:
            log.critical("The source file changed during processing: %s", source)

    if source_changed:
        raise RelabelError(f"The source file changed during processing: {source}. Review it before use.")
    return {
        "tool_version": TOOL_VERSION,
        "app": office_app.name,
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
        "python_read_check": readable,
        "label_before": asdict(before),
        "label_after": asdict(after),
        "justification": justification,
        "pdf": pdf_report,
    }


def finish_pdf(staging_pdf, destination, export_error, public, restricted_ids, allow_encrypted_output=False):
    """Check the PDF Office saved from the verified Public copy and publish it. Never raises for PDF problems:
    returns {"status": verified | unverified | encrypted | failed, ...}."""
    def failed(message):
        log.error("%s", message)
        return {"status": "failed", "output": None, "message": message}

    if export_error:
        return failed(export_error)
    if not staging_pdf.is_file() or file_container(staging_pdf) == "unknown":
        return failed("PDF not made: Office reported success but saved no PDF.")
    container = file_container(staging_pdf)
    ids = pdf_label_ids(staging_pdf)
    restricted_found = ids & {i.lower() for i in restricted_ids}
    public_found = ids & {i.lower() for i in public.ids}
    if restricted_found:
        return failed("PDF not published: it still names the Restricted label "
                      f"({', '.join(sorted(restricted_found))}).")
    if ids and not public_found:
        return failed(f"PDF not published: it names label ID(s) {', '.join(sorted(ids))}, not the Public label.")
    if container != "pdf":
        message = f"The PDF Office saved is a {CONTAINER_TEXT[container]}: the Public label or your rights keep it encrypted."
        if not allow_encrypted_output:
            return failed(message + " Not published.")
        log.warning(message)
        status = "encrypted"
    elif public_found:
        status = "verified"
    else:
        status = "unverified"
        log.warning("%s: Office saved the PDF, but no label was found in its metadata. Check its label in "
                    "Edge or File Explorer before use.", destination.name)
    try:
        publish(staging_pdf, destination)
    except (RelabelError, OSError) as error:
        return failed(f"PDF not published: {error}")
    log.info("Published: %s", destination)
    return {"status": status, "output": str(destination), "sha256": sha256(destination),
            "container": container, "label_ids_found": sorted(ids)}


# ---------------------------------------------------------------------------
# Pipeline (many files)
# ---------------------------------------------------------------------------
def _same_name_key(path):
    return (str(path.parent).lower(), path.stem.lower())   # Windows file names ignore case.


def pair_pdfs(sources):
    """Match each PDF with the Word/Excel file it was made from: same folder, same name (Report.pdf + Report.docx).

    Returns {pdf: original or None} and {pdf: reason} for PDFs without a single original.
    """
    originals = {}
    for source in sources:
        if source.suffix.lower() not in PDF_FORMATS:
            originals.setdefault(_same_name_key(source), []).append(source)
    pairs, reasons = {}, {}
    for pdf in (s for s in sources if s.suffix.lower() in PDF_FORMATS):
        found = originals.get(_same_name_key(pdf), [])
        pairs[pdf] = found[0] if len(found) == 1 else None
        if not found:
            reasons[pdf] = (f"no Word or Excel file named {pdf.stem} next to it, so no Public PDF can be made "
                            "from its original")
        elif len(found) > 1:
            reasons[pdf] = (f"{' and '.join(f.name for f in found)} are both next to it; can't tell which one "
                            "it was made from")
    return pairs, reasons


def relabel_many(sources, restricted, public, justification, *, pdf_copies="none", **options):
    """Relabel each Excel/Word file. One failure doesn't stop the rest.

    pdf_copies: "matching" saves a Public PDF (<name>_SB.pdf, made by Word/Excel) for Word/Excel files that have a
    PDF of the same name next to them; "all" for every relabeled file; "none" never. PDFs that are replaced this
    way get status "pdf-done"; other PDFs are listed as "manual".
    """
    if pdf_copies not in PDF_COPIES:
        raise RelabelError(f"pdf_copies must be one of {', '.join(PDF_COPIES)}, not {pdf_copies!r}.")
    pairs, reasons = pair_pdfs(sources)
    if pdf_copies == "all":
        make_pdf = {s for s in sources if s.suffix.lower() not in PDF_FORMATS}
    elif pdf_copies == "matching":
        make_pdf = {original for original in pairs.values() if original is not None}
    else:
        make_pdf = set()
    office_results = {}
    results = []
    for index, source in enumerate(sources, 1):
        if source.suffix.lower() in PDF_FORMATS:
            results.append(source)   # Filled in below, once its original (if any) is done.
            continue
        print(f"[{index}/{len(sources)}] {source.name}", flush=True)
        try:
            report = relabel(source, restricted, public, justification, pdf_copy=source in make_pdf, **options)
            entry = {"source": str(source), "status": "ok", "report": report}
        except AlreadyMaskable as error:
            log.info("%s: %s", source.name, error)
            entry = {"source": str(source), "status": "skipped", "message": str(error)}
        except RelabelError as error:
            log.error("%s: %s", source.name, error)
            entry = {"source": str(source), "status": "failed", "message": str(error)}
        except OSError as error:
            log.error("%s: %s", source.name, error)
            entry = {"source": str(source), "status": "failed", "message": f"{type(error).__name__}: {error}"}
        office_results[source] = entry
        results.append(entry)
    for position, item in enumerate(results):
        if isinstance(item, Path):
            results[position] = _pdf_result(item, pairs.get(item), office_results, reasons, pdf_copies)
    return results


def _pdf_result(pdf, original, office_results, reasons, pdf_copies):
    entry = {"source": str(pdf), "status": "manual", "container": file_container(pdf)}
    if original is None:
        entry["message"] = reasons.get(pdf, "not changed")
        return entry
    entry["original"] = str(original)
    if pdf_copies == "none":
        entry["message"] = f"PDF copies are off (pdf_copies = none); its original is {original.name}"
        return entry
    done = office_results[original]
    pdf_report = (done.get("report") or {}).get("pdf") or {}
    if done["status"] == "ok" and pdf_report.get("output"):
        entry.update(status="pdf-done", output=pdf_report["output"], pdf_status=pdf_report["status"],
                     message=f"made {Path(pdf_report['output']).name} from {original.name}")
    elif done["status"] == "skipped":
        entry["message"] = (f"its original {original.name} was skipped ({done['message']}), so no new PDF was "
                            "made. Check this PDF's label yourself")
    elif done["status"] == "ok":
        entry["message"] = f"{original.name} was relabeled, but its PDF was not made: {pdf_report.get('message')}"
    else:
        entry["message"] = f"its original {original.name} failed, so no new PDF was made"
    return entry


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
        raise RelabelError("Relabeling needs Windows with desktop Excel/Word (Microsoft 365 Apps).")


def build_parser():
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--debug", action="store_true", help="Show debug messages on the console")
    commands = parser.add_subparsers(dest="mode")
    inspect_cmd = commands.add_parser("inspect", help="Show label and protection state (read-only)")
    relabel_cmd = commands.add_parser("relabel", help="Save verified Public copies of Restricted files")
    for command in (inspect_cmd, relabel_cmd):
        command.add_argument("paths", nargs="+", help="Excel, Word or PDF files, folders, or .zip files")
        command.add_argument("--recursive", action="store_true", help="Include subfolders")
        command.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT_SECONDS, help="Seconds per file")
        command.add_argument("--config", help="Path to labels.json (default: next to this script)")
    relabel_cmd.add_argument("--justification")
    relabel_cmd.add_argument("--output-dir")
    relabel_cmd.add_argument("--output-suffix", default=DEFAULT_OUTPUT_SUFFIX,
                             help="Added to output file names (default: _SB, so Book.xlsx -> Book_SB.xlsx)")
    relabel_cmd.add_argument("--pdf-copies", choices=PDF_COPIES, default="matching",
                             help="Also save Public copies as <name>_SB.pdf, made by Word/Excel: 'matching' (default) "
                                  "when a PDF with the same name is next to the Word/Excel file, 'all', or 'none'")
    relabel_cmd.add_argument("--staging-dir")
    relabel_cmd.add_argument("--target", choices=["public", "internal"], default="public",
                             help="Label to give Restricted files (default: public)")
    relabel_cmd.add_argument("--allow-encrypted-output", action="store_true",
                             help="Publish even if the Public copy is still encrypted")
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
    paths = RUN_CONFIG.get("paths") or RUN_CONFIG.get("path") or []
    if isinstance(paths, (str, Path)):
        paths = [paths]
    if not paths:
        paths = [input("File, folder or .zip path: ")]
    return argparse.Namespace(
        mode=mode,
        paths=[str(p) for p in paths],
        recursive=bool(RUN_CONFIG.get("recursive")),
        justification=RUN_CONFIG.get("justification") or None,
        output_dir=RUN_CONFIG.get("output_dir") or None,
        output_suffix=RUN_CONFIG.get("output_suffix") or DEFAULT_OUTPUT_SUFFIX,
        pdf_copies=(RUN_CONFIG.get("pdf_copies") or "matching").strip().lower(),
        staging_dir=None,
        config=None,
        target=(RUN_CONFIG.get("target") or "public").strip().lower(),
        timeout=int(RUN_CONFIG.get("timeout_seconds") or DEFAULT_TIMEOUT_SECONDS),
        allow_encrypted_output=bool(RUN_CONFIG.get("allow_encrypted_output")),
        debug=False,
    )


def _print_inspection(report, labels=None):
    print(f"\n{report['path']}")
    print(f"  Type:       {report['type']}")
    label = report["label"]
    if label and labels is not None:
        kind = labels.kind_of(Label.from_record(label, "The file's label"))
        print(f"  Configured: {kind.capitalize() if kind else 'NOT one of the labels in labels.json'}")
    pdf_ids = report.get("pdf_label_ids")
    if pdf_ids:
        print(f"  Label IDs in the PDF's metadata: {', '.join(pdf_ids)}")
        if labels is not None:
            kinds = [kind for kind, configured in labels.items() if configured.ids & set(pdf_ids)]
            print(f"  Configured: {', '.join(k.capitalize() for k in kinds) or 'NOT one of the labels in labels.json'}")
        print("  (Read from the PDF's metadata. Edge or File Explorer shows the label Purview applies.)")
    elif not report["label_readable"]:
        print("  Label:      not readable here (no label found in the PDF's metadata, or the PDF is protected; "
              "check it in Edge or with the Purview File Explorer labeler)")
    elif label:
        print(f"  Label name: {label['name'] or '(Office did not supply a name)'}")
        print(f"  Label ID:   {label['label_id']}")
        print(f"  Tenant ID:  {label['site_id']}")
    else:
        print("  Label:      (no sensitivity label)")
    print(f"  File state: {CONTAINER_TEXT[report['container']]}")


def _labels_if_configured(path=None):
    """For 'inspect': show which configured label a file has, if labels.json is usable."""
    try:
        return load_labels(path)
    except RelabelError as error:
        log.debug("labels.json not used for inspect: %s", error)
        return None


def run_inspect(paths, timeout, config=None):
    failures = 0
    labels = _labels_if_configured(config)
    for path in paths:
        try:
            if path.suffix.lower() not in PDF_FORMATS:
                require_windows()
            _print_inspection(inspect(path, timeout=timeout), labels)
        except (RelabelError, OSError) as error:
            failures += 1
            log.error("%s: %s", path.name, error)
    return 1 if failures else 0


PDF_STATUS_TEXT = {
    "verified": "Public label found in the PDF",
    "unverified": "no label found in the PDF's metadata: check it in Edge or File Explorer",
    "encrypted": "STILL ENCRYPTED",
}


def run_relabel(paths, args):
    check_output_suffix(getattr(args, "output_suffix", None))  # Fail before any work.
    pdf_copies = (getattr(args, "pdf_copies", None) or "none").strip().lower()
    if pdf_copies not in PDF_COPIES:
        raise RelabelError(f"pdf_copies must be one of {', '.join(PDF_COPIES)}, not {pdf_copies!r}.")
    office_files = [p for p in paths if p.suffix.lower() not in PDF_FORMATS]
    office_versions = {}
    if office_files:
        require_windows()
        labels = load_labels(args.config)
        target_kind = getattr(args, "target", "public") or "public"
        target = labels.get(target_kind)
        maskable = [label for label in labels.maskable() if not label.matches(target)]
        restricted, public = labels.restricted, target
        justification = args.justification or input("Justification for the label change: ")
        if not justification.strip():
            raise RelabelError("Enter the justification for the label change.")
        needed = [app for app in (EXCEL, WORD) if any(office_app_for(p) is app for p in office_files)]
        office_versions = preflight(needed, args.timeout)
    else:
        restricted = public = justification = None
        maskable, target_kind = [], "public"
    results = relabel_many(
        paths, restricted, public, justification,
        output_dir=args.output_dir, staging_dir=args.staging_dir, timeout=args.timeout,
        allow_encrypted_output=args.allow_encrypted_output,
        maskable=maskable, output_suffix=getattr(args, "output_suffix", None) or DEFAULT_OUTPUT_SUFFIX,
        pdf_copies=pdf_copies,
    )
    report_path = write_report({"tool_version": TOOL_VERSION, "office_versions": office_versions,
                                "results": results})

    print("\nSummary")
    for result in results:
        name = Path(result["source"]).name
        if result["status"] == "ok":
            report = result["report"]
            print(f"  OK      {name} -> {report['output']} "
                  f"({'not encrypted' if report['output_container'] == 'zip' else 'STILL ENCRYPTED'})")
            pdf = report.get("pdf")
            if pdf and pdf.get("output"):
                print(f"          + PDF {pdf['output']} ({PDF_STATUS_TEXT[pdf['status']]})")
            elif pdf:
                print(f"          + {pdf['message']}")
        elif result["status"] == "pdf-done":
            print(f"  PDF OK  {name}: {result['message']} ({PDF_STATUS_TEXT[result['pdf_status']]})")
        elif result["status"] == "manual":
            print(f"  MANUAL  {name}: {result['message']} ({CONTAINER_TEXT[result['container']]})")
        elif result["status"] == "skipped":
            print(f"  SKIPPED {name}: {result['message']}")
        else:
            print(f"  FAILED  {name}: {result['message'].splitlines()[0]}")
    if any(r["status"] == "manual" for r in results):
        print("\n" + PDF_GUIDANCE)
    if any(r["status"] == "ok" for r in results):
        print("\nReminder: relabeled copies are unencrypted and still contain PII until your masking app has run.")
    print(f"\nAudit report: {report_path}")
    if any(r["status"] == "failed" for r in results):
        return 1
    pdf_missing = any(r["status"] == "ok" and (r["report"].get("pdf") or {}).get("status") == "failed"
                      for r in results)
    return 2 if pdf_missing or any(r["status"] == "manual" for r in results) else 0


def main(argv=None):
    """Exit codes: 0 all done, 1 a failure, 2 no failures but PDFs need a manual step, 130 canceled."""
    argv = sys.argv[1:] if argv is None else list(argv)
    try:
        args = build_parser().parse_args(_legacy_argv(argv)) if argv else None
        setup_logging(console_level=logging.DEBUG if args and args.debug else logging.INFO)
        if args is None or args.mode is None:
            args = _args_from_run_config()
        paths, errors = expand_paths(args.paths, args.recursive)
        for value, message in errors.items():
            log.error("%s", message)
        if not paths:
            raise RelabelError("No files to process.")
        if args.mode == "inspect":
            code = run_inspect(paths, args.timeout, getattr(args, "config", None))
        else:
            code = run_relabel(paths, args)
        return 1 if errors else code
    except (RelabelError, OSError, EOFError) as error:
        log.error("Failed: %s", error or "Input was closed.")
        log.debug("Details:\n%s", traceback.format_exc())
        return 1
    except KeyboardInterrupt:
        log.error("Canceled.")
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
