"""Work out what state a PDF is in, using only read-only checks.

The point is to separate three things that look the same to a person ("it won't open"):

* the bytes are damaged (empty, zero-filled, truncated, unparseable),
* the bytes are fine but access is blocked (Purview protection, a password, a file lock,
  an online-only OneDrive placeholder, file-system permissions),
* the file is fine and readable.

The file is opened read-only, read once into memory and parsed from memory, so the checks
cannot lock, modify or "touch" it. Nothing is decrypted.
"""

import hashlib
import os
import re
import stat
from dataclasses import dataclass, field

try:                                    # Optional: structural parsing. Byte checks work without it.
    import pymupdf
except ImportError:                     # pragma: no cover - depends on the machine
    pymupdf = None
try:                                    # Fallback parser: pure Python, BSD licence (pip install pypdf).
    import pypdf
except ImportError:                     # pragma: no cover
    pypdf = None

BACKEND = "auto"                        # "auto" (PyMuPDF, else pypdf), "pymupdf", "pypdf" or "bytes"

MAX_READ_BYTES = 1024 * 1024 * 1024     # Refuse to load files over 1 GB into memory.

PDF_MAGIC = b"%PDF-"
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"
IRM_MARKER = b"MicrosoftIRMServices"     # Name of the Microsoft protection handler in protected PDFs.
PAYLOAD_MARKER = b"/EncryptedPayload"    # Wrapper-document dictionary for an encrypted payload.
ENCRYPT_RE = re.compile(rb"/Encrypt\s*(\d+\s+\d+\s+R|<<)")
STARTXREF_RE = re.compile(rb"startxref\s+(\d+)\s+%%EOF")

# Windows file attributes (os.stat().st_file_attributes). Values from the Windows SDK (winnt.h).
FILE_ATTRIBUTE_OFFLINE = 0x1000
FILE_ATTRIBUTE_RECALL_ON_OPEN = 0x40000
FILE_ATTRIBUTE_PINNED = 0x80000
FILE_ATTRIBUTE_UNPINNED = 0x100000
FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS = 0x400000
CLOUD_ONLY_MASK = FILE_ATTRIBUTE_OFFLINE | FILE_ATTRIBUTE_RECALL_ON_OPEN | FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS

ERROR_ACCESS_DENIED = 5
ERROR_SHARING_VIOLATION = 32
ERROR_LOCK_VIOLATION = 33

# status -> (category, what it means, what to do)
STATUSES = {
    "OK": ("ok", "Readable, unencrypted PDF; structure parsed cleanly.", "Nothing to fix."),
    "OK_REPAIRED": ("damaged",
                    "Readable only after the PDF reader repaired its cross-reference table.",
                    "Restore from a backup or the source system; viewers differ in how well they repair."),
    "PURVIEW_PROTECTED": ("access",
                          "Intact Microsoft Purview/RMS-protected PDF: an unencrypted cover page with the "
                          "real document embedded as an encrypted payload. Browsers and PDF libraries "
                          "can only show the cover page.",
                          "Open it in a Purview-aware reader (Adobe Acrobat Reader opens your files) while "
                          "signed in with an account that has rights. If that fails, check sign-in, network and whether your rights have expired."),
    "PURVIEW_PAYLOAD_DAMAGED": ("damaged",
                                "Purview-protected PDF whose encrypted payload is missing, empty or cut short.",
                                "The bytes are damaged; restore from a backup or the source system."),
    "PASSWORD_PROTECTED": ("access", "PDF encrypted with standard PDF security (password or permissions).",
                           "Open with the password from the document owner."),
    "PERMISSIONS_RESTRICTED": ("ok", "Opens without a password, but the author restricted some actions "
                               "(standard PDF permissions, e.g. no editing).",
                               "Viewing works. Changing it (including redaction) needs the owner's permission."),
    "LOCKED": ("access", "Another program holds the file open without sharing (Windows sharing violation).",
               "Close the program holding it (often a viewer, sync client or scanner) and try again."),
    "ACCESS_DENIED": ("access", "The file system refused read access to your account.",
                      "Ask the folder owner for access; this is not corruption."),
    "CLOUD_ONLY": ("access",
                   "OneDrive/SharePoint online-only placeholder: the bytes are not on this computer and "
                   "opening it starts a download, which fails offline or on a slow connection.",
                   "Right-click > 'Always keep on this device' while online, then run the check again."),
    "MISSING": ("access", "No file at this path.", "Check the path; the file may have moved or been renamed."),
    "EMPTY": ("damaged", "The file has 0 bytes.", "Restore from a backup or the source system."),
    "ZEROED": ("damaged", "The file is filled with zero bytes (typical of an interrupted copy or sync).",
               "Restore from a backup or the source system."),
    "TRUNCATED": ("damaged", "The end of the PDF is missing (no %%EOF / startxref), so it was cut short.",
                  "Restore from a backup; re-download or re-copy it and compare hashes."),
    "MALFORMED": ("damaged", "Starts like a PDF but cannot be parsed.",
                  "Restore from a backup or the source system."),
    "NOT_PDF": ("wrong-content", "The file is not a PDF despite its name.",
                "See the evidence: often a saved sign-in/error web page or a different file type."),
    "UNREADABLE": ("access", "The file could not be read for another reason (see evidence).",
                   "See the evidence."),
}


@dataclass
class Finding:
    path: str
    status: str
    evidence: list = field(default_factory=list)
    size: int = None
    sha256: str = None
    pages: int = None
    label_ids: list = field(default_factory=list)
    attributes: int = None

    @property
    def category(self):
        return STATUSES[self.status][0]

    @property
    def meaning(self):
        return STATUSES[self.status][1]

    @property
    def advice(self):
        return STATUSES[self.status][2]

    def as_dict(self):
        return {"path": self.path, "status": self.status, "category": self.category,
                "meaning": self.meaning, "advice": self.advice, "evidence": list(self.evidence),
                "size": self.size, "sha256": self.sha256, "pages": self.pages,
                "label_ids": list(self.label_ids), "attributes": self.attributes}


def file_attributes(path):
    """Windows file attributes, or None on other systems."""
    return getattr(os.stat(path), "st_file_attributes", None)


def describe_attributes(attrs):
    if attrs is None:
        return []
    names = [("OFFLINE", FILE_ATTRIBUTE_OFFLINE), ("RECALL_ON_OPEN", FILE_ATTRIBUTE_RECALL_ON_OPEN),
             ("RECALL_ON_DATA_ACCESS", FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS),
             ("PINNED (always keep on this device)", FILE_ATTRIBUTE_PINNED),
             ("UNPINNED (free up space)", FILE_ATTRIBUTE_UNPINNED),
             ("READONLY", stat.FILE_ATTRIBUTE_READONLY if hasattr(stat, "FILE_ATTRIBUTE_READONLY") else 0x1)]
    return [name for name, bit in names if attrs & bit]


def read_bytes(path):
    """Read the whole file read-only. Returns (data, None) or (None, (status, evidence))."""
    try:
        size = os.path.getsize(path)
        if size > MAX_READ_BYTES:
            return None, ("UNREADABLE", f"File is {size} bytes; over the {MAX_READ_BYTES}-byte limit.")
        with open(path, "rb") as handle:
            return handle.read(), None
    except FileNotFoundError:
        return None, ("MISSING", "File not found when reading.")
    except PermissionError as exc:
        code = getattr(exc, "winerror", None)
        if code in (ERROR_SHARING_VIOLATION, ERROR_LOCK_VIOLATION):
            return None, ("LOCKED", f"Windows error {code}: {exc.strerror}")
        if code == ERROR_ACCESS_DENIED or code is None:
            return None, ("ACCESS_DENIED", f"PermissionError: {exc.strerror}")
        return None, ("UNREADABLE", f"PermissionError (Windows error {code}): {exc.strerror}")
    except OSError as exc:
        return None, ("UNREADABLE", f"{type(exc).__name__} (errno {exc.errno}, "
                                     f"Windows error {getattr(exc, 'winerror', None)}): {exc.strerror}")


def sniff_other_format(head):
    lowered = head[:512].lstrip().lower()
    if head.startswith(OLE_MAGIC):
        return "OLE compound file (an encrypted Office file, or a legacy protected .pfile)"
    if head.startswith(ZIP_MAGIC):
        return "ZIP container (an Office file or archive)"
    if lowered.startswith((b"<!doctype html", b"<html")) or b"<html" in lowered:
        return "HTML web page (often a sign-in or error page saved under a .pdf name)"
    if lowered.startswith((b"{", b"[")):
        return "JSON text (often an error response saved under a .pdf name)"
    return f"unrecognized content; first bytes {head[:8].hex(' ')}"


def check_tail(data):
    """Return a list of truncation evidence; empty if the end of the file looks complete."""
    tail = data[-2048:]
    problems = []
    if b"%%EOF" not in tail:
        problems.append("no %%EOF marker in the last 2 KB")
    match = None
    for match in STARTXREF_RE.finditer(tail):
        pass
    if match is None:
        problems.append("no 'startxref <offset> %%EOF' at the end")
    elif int(match.group(1)) >= len(data):
        problems.append(f"startxref points to offset {match.group(1)}, past the end of the file ({len(data)} bytes)")
    return problems


def zero_filled(data):
    """True when the file is zero bytes throughout (checked on the start, end and evenly spaced samples)."""
    if data[:65536].count(0) != len(data[:65536]) or data[-65536:].count(0) != len(data[-65536:]):
        return False
    step = max(1, len(data) // 64)
    return all(b == 0 for b in data[::step])


def label_ids_in(path):
    try:
        import relabel                         # Reuse the relabel tool's read-only label scan.
        return sorted(relabel.pdf_label_ids(path))
    except Exception:                           # Not fatal: labels are information only.
        return []


def parse(data):
    """Parse from memory with PyMuPDF. Returns (doc_or_None, repaired, warnings, error)."""
    pymupdf.TOOLS.mupdf_display_errors(False)
    pymupdf.TOOLS.reset_mupdf_warnings()
    try:
        doc = pymupdf.open(stream=data, filetype="pdf")
    except Exception as exc:
        return None, False, pymupdf.TOOLS.mupdf_warnings(), f"{type(exc).__name__}: {exc}"
    return doc, bool(doc.is_repaired), pymupdf.TOOLS.mupdf_warnings(), None


def check_payload(doc, finding):
    """For a Purview wrapper: check that the embedded encrypted payload is present and complete.

    The payload's encrypted bytes are only measured and hashed; they are never decrypted.
    """
    if doc.embfile_count() == 0:
        finding.evidence.append("wrapper has no embedded payload file")
        return False
    sizes = []
    for index in range(doc.embfile_count()):
        info = doc.embfile_info(index)
        try:
            payload = doc.embfile_get(index)
        except Exception as exc:
            finding.evidence.append(f"payload '{info.get('filename')}' cannot be read: {type(exc).__name__}")
            return False
        declared = info.get("size")
        sizes.append(len(payload))
        if not payload:
            finding.evidence.append(f"payload '{info.get('filename')}' is empty")
            return False
        if isinstance(declared, int) and declared > 0 and declared != len(payload):
            finding.evidence.append(f"payload '{info.get('filename')}' is {len(payload)} bytes, "
                                    f"but the PDF declares {declared}")
            return False
    finding.evidence.append(f"embedded encrypted payload present ({', '.join(map(str, sizes))} bytes); not decrypted")
    return True


def diagnose(path, read_cloud_only=False):
    """Classify one file. Never writes to it. Returns a Finding."""
    path = os.fspath(path)
    finding = Finding(path=path, status="OK")
    if not os.path.exists(path):
        finding.status = "MISSING"
        return finding
    try:
        finding.attributes = file_attributes(path)
        finding.size = os.path.getsize(path)
    except OSError as exc:
        finding.status = "UNREADABLE"
        finding.evidence.append(f"cannot stat the file: {exc}")
        return finding
    if finding.attributes is not None:
        names = describe_attributes(finding.attributes)
        if names:
            finding.evidence.append("Windows attributes: " + ", ".join(names))
        if finding.attributes & CLOUD_ONLY_MASK and not read_cloud_only:
            finding.status = "CLOUD_ONLY"
            finding.evidence.append("not read, because reading would start a download "
                                    "(set read_cloud_only to read it anyway)")
            return finding

    data, problem = read_bytes(path)
    if problem:
        finding.status, note = problem
        finding.evidence.append(note)
        return finding
    finding.size = len(data)
    finding.sha256 = hashlib.sha256(data).hexdigest()

    if not data:
        finding.status = "EMPTY"
        return finding
    if zero_filled(data):
        finding.status = "ZEROED"
        finding.evidence.append(f"all {len(data)} sampled bytes are 0x00")
        return finding
    header_at = data.find(PDF_MAGIC, 0, 1024)
    if header_at < 0:
        finding.status = "NOT_PDF"
        finding.evidence.append(sniff_other_format(data[:1024]))
        return finding
    if header_at:
        finding.evidence.append(f"%PDF- header found at offset {header_at} instead of 0 (tolerated by most readers)")

    tail_problems = check_tail(data)
    purview = IRM_MARKER in data or PAYLOAD_MARKER in data
    encrypted = bool(ENCRYPT_RE.search(data))
    if purview:
        markers = [name for name, marker in (("MicrosoftIRMServices", IRM_MARKER),
                                             ("/EncryptedPayload", PAYLOAD_MARKER)) if marker in data]
        finding.evidence.append("Microsoft protection markers found: " + ", ".join(markers))
    if encrypted and not purview:
        finding.evidence.append("standard PDF /Encrypt dictionary found")
    finding.label_ids = label_ids_in(path)
    if finding.label_ids:
        finding.evidence.append("sensitivity label IDs in metadata: " + ", ".join(finding.label_ids))

    if tail_problems:
        finding.status = "PURVIEW_PAYLOAD_DAMAGED" if purview else "TRUNCATED"
        finding.evidence.extend(tail_problems)
        return finding

    parser = backend()
    if parser == "pypdf":
        return _structure_pypdf(data, finding, purview, encrypted)
    if parser is None:
        finding.evidence.append("no PDF parser installed (PyMuPDF or pypdf): structure not parsed, byte checks only")
        finding.status = "PURVIEW_PROTECTED" if purview else "PASSWORD_PROTECTED" if encrypted else "OK"
        return finding
    return _structure_pymupdf(data, finding, purview, encrypted)


def backend():
    """The structural parser in use: 'pymupdf', 'pypdf' or None (byte checks only)."""
    if BACKEND == "bytes":
        return None
    if BACKEND in ("auto", "pymupdf") and pymupdf is not None:
        return "pymupdf"
    if BACKEND in ("auto", "pypdf") and pypdf is not None:
        return "pypdf"
    return None


def _structure_pymupdf(data, finding, purview, encrypted):
    doc, repaired, warnings, error = parse(data)
    if error:
        finding.status = "PURVIEW_PAYLOAD_DAMAGED" if purview else "MALFORMED"
        finding.evidence.append("parser error: " + error)
        return finding
    try:
        if warnings:
            finding.evidence.append("parser warnings: " + warnings.replace("\n", " | ")[:400])
        if repaired:
            finding.evidence.append("PyMuPDF had to repair the file to open it")
        if doc.needs_pass:
            finding.status = "PASSWORD_PROTECTED"
            finding.evidence.append("a password is required to open it")
            return finding
        finding.pages = doc.page_count
        encrypted = encrypted or doc.is_encrypted or bool((doc.metadata or {}).get("encryption"))
        if encrypted:
            finding.evidence.append(f"encrypted without an open password ({(doc.metadata or {}).get('encryption')}); "
                                    f"permissions flags {doc.permissions}")
        if purview:
            finding.status = "PURVIEW_PROTECTED" if check_payload(doc, finding) else "PURVIEW_PAYLOAD_DAMAGED"
            return finding
        for number in range(doc.page_count):
            try:
                doc.load_page(number).get_text("text")
            except Exception as exc:
                finding.status = "MALFORMED"
                finding.evidence.append(f"page {number + 1} cannot be read: {type(exc).__name__}: {exc}")
                return finding
        if encrypted:
            finding.status = "PERMISSIONS_RESTRICTED"
        elif repaired:
            finding.status = "OK_REPAIRED"
        return finding
    finally:
        doc.close()


def _structure_pypdf(data, finding, purview, encrypted):
    """Same checks as the PyMuPDF path, with pypdf. 'Repaired' = strict parsing fails, lenient succeeds."""
    import io
    import logging
    finding.evidence.append("parsed with pypdf")
    messages = []
    handler = logging.Handler()
    handler.emit = lambda record: messages.append(record.getMessage())
    logger = logging.getLogger("pypdf")
    logger.addHandler(handler)
    old_level, old_propagate = logger.level, logger.propagate
    logger.setLevel(logging.WARNING)
    logger.propagate = False                      # keep parser chatter out of the console
    try:
        repaired = False
        try:
            reader = pypdf.PdfReader(io.BytesIO(data), strict=True)
            _touch_pages(reader)
        except Exception as strict_error:
            repaired = True
            try:
                reader = pypdf.PdfReader(io.BytesIO(data), strict=False)
                _touch_pages(reader)
            except Exception as exc:
                if type(exc).__name__ == "DependencyError" and encrypted:
                    finding.status = "PASSWORD_PROTECTED"      # Encrypted; not damaged. Say what is missing.
                    finding.evidence.append(f"encrypted; cannot test for an open password ({exc}; "
                                            "install 'cryptography' to check)")
                    return finding
                finding.status = "PURVIEW_PAYLOAD_DAMAGED" if purview else "MALFORMED"
                finding.evidence.append(f"parser error: {type(exc).__name__}: {exc}")
                return finding
            finding.evidence.append(f"strict parsing failed ({type(strict_error).__name__}: "
                                    f"{str(strict_error)[:150]}); readable only leniently")
        if reader.is_encrypted:
            encrypted = True
            try:
                opened = reader.decrypt("")
            except Exception as exc:              # e.g. AES needs the 'cryptography' package
                finding.status = "PASSWORD_PROTECTED"
                finding.evidence.append(f"encrypted; cannot test for an open password ({type(exc).__name__}: "
                                        f"{str(exc)[:150]})")
                return finding
            if not opened:
                finding.status = "PASSWORD_PROTECTED"
                finding.evidence.append("a password is required to open it")
                return finding
            finding.evidence.append(f"encrypted without an open password; permissions "
                                    f"{reader.user_access_permissions!r}")
        finding.pages = len(reader.pages)
        if purview:
            finding.status = "PURVIEW_PROTECTED" if _pypdf_payload(reader, finding) else "PURVIEW_PAYLOAD_DAMAGED"
            return finding
        for number, page in enumerate(reader.pages):
            try:
                page.extract_text()
            except Exception as exc:
                finding.status = "MALFORMED"
                finding.evidence.append(f"page {number + 1} cannot be read: {type(exc).__name__}: {exc}")
                return finding
        if messages:
            finding.evidence.append("parser warnings: " + " | ".join(messages)[:400])
        if encrypted:
            finding.status = "PERMISSIONS_RESTRICTED"
        elif repaired:
            finding.status = "OK_REPAIRED"
        return finding
    finally:
        logger.removeHandler(handler)
        logger.setLevel(old_level)
        logger.propagate = old_propagate


def _touch_pages(reader):
    """Load the page tree, unless the file is encrypted (pypdf can only do that after decrypt)."""
    if not reader.is_encrypted:
        len(reader.pages)


def _pypdf_payload(reader, finding):
    """pypdf version of check_payload: the embedded payload must exist and be non-empty. Never decrypted."""
    try:
        attachments = reader.attachments
        sizes = [len(blob) for blobs in attachments.values() for blob in blobs]
    except Exception as exc:
        finding.evidence.append(f"embedded payload cannot be read: {type(exc).__name__}")
        return False
    if not sizes:
        finding.evidence.append("wrapper has no embedded payload file")
        return False
    if min(sizes) == 0:
        finding.evidence.append("embedded payload is empty")
        return False
    finding.evidence.append(f"embedded encrypted payload present ({', '.join(map(str, sizes))} bytes); not decrypted")
    return True


def repeated_open(path, times=5):
    """Reproduction for "it corrupts after 2-3 opens": read and parse the file several times.

    Each pass reads the bytes read-only, hashes them and (if PyMuPDF is installed) parses them from
    memory. If any pass sees different bytes, something else changed the file between passes.
    Returns a dict with per-pass results; nothing is written.
    """
    import time
    passes = []
    for number in range(1, times + 1):
        started = time.perf_counter()
        finding = diagnose(path, read_cloud_only=True)
        passes.append({"pass": number, "status": finding.status, "sha256": finding.sha256,
                       "size": finding.size, "seconds": round(time.perf_counter() - started, 4)})
    hashes = {p["sha256"] for p in passes}
    statuses = {p["status"] for p in passes}
    return {"path": os.fspath(path), "passes": passes, "bytes_stable": len(hashes) == 1,
            "status_stable": len(statuses) == 1}
