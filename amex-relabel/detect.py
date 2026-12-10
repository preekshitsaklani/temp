"""Identify a file's real format and protection from its bytes. Read-only: nothing is decrypted or changed.

Results (FileState):
  family      "excel" | "word" | "pdf" | "unknown"     (from the content, checked against the extension)
  container   "zip" | "ole" | "pdf" | "unknown"
  protection  "none"            not encrypted
              "purview"         Microsoft Purview / Rights Management (RMS) encryption
              "password"        ordinary password encryption (Office "Encrypt with Password", PDF standard security)
              "legacy-binary"   legacy .xls/.doc binary file (no built-in labels)
              "unknown-ole"     compound file that is neither of the above

How it decides (documented file formats):
  * Office Open XML is a ZIP package; [Content_Types].xml names the main part (spreadsheetml / wordprocessingml).
  * An encrypted Office file is an OLE compound file [MS-OFFCRYPTO]. Rights Management stores the payload in the
    "DRMEncryptedDataSpace" data space; password encryption uses "StrongEncryptionDataSpace" with an
    "EncryptionInfo" stream. Stream names are UTF-16LE in the compound file directory.
  * A PDF protected by Purview/RMS (the "Microsoft IRM Protection for PDF" format) declares the
    "MicrosoftIRMServices" security handler; other encrypted PDFs have an /Encrypt dictionary.
The family of an encrypted Office file can't be read without decrypting it, so the extension is used for it.
"""

from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
import zipfile

ZIP_MAGIC = b"PK\x03\x04"
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
PDF_MAGIC = b"%PDF-"
PDF_IRM_MARKER = b"MicrosoftIRMServices"
PDF_ENCRYPT_MARKER = b"/Encrypt"

OLE_RMS_MARKERS = tuple(name.encode("utf-16-le") for name in ("DRMEncryptedDataSpace", "DRMEncryptedTransform"))
OLE_PASSWORD_MARKERS = tuple(name.encode("utf-16-le") for name in ("StrongEncryptionDataSpace",))
OLE_ENCRYPTED_PACKAGE = "EncryptedPackage".encode("utf-16-le")
OLE_LEGACY_WORD = "WordDocument".encode("utf-16-le")
OLE_LEGACY_EXCEL = tuple(name.encode("utf-16-le") for name in ("Workbook", "Book"))

EXCEL_SUFFIXES = frozenset({".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm"})
WORD_SUFFIXES = frozenset({".docx", ".docm", ".dotx", ".dotm"})
PDF_SUFFIXES = frozenset({".pdf"})

CONTENT_TYPE_FAMILIES = (
    (b"spreadsheetml", "excel"),
    (b"ms-excel.sheet.binary", "excel"),
    (b"ms-excel.sheet.macroEnabled", "excel"),
    (b"ms-excel.template", "excel"),
    (b"wordprocessingml", "word"),
    (b"ms-word.document.macroEnabled", "word"),
    (b"ms-word.template", "word"),
)


@dataclass(frozen=True)
class FileState:
    path: str
    extension_family: str
    family: str
    container: str
    protection: str
    detail: str

    def to_dict(self):
        return asdict(self)


def family_from_suffix(path):
    suffix = Path(path).suffix.lower()
    if suffix in EXCEL_SUFFIXES:
        return "excel"
    if suffix in WORD_SUFFIXES:
        return "word"
    if suffix in PDF_SUFFIXES:
        return "pdf"
    return "unknown"


def scan_markers(path, markers, chunk_size=1024 * 1024):
    """Return the set of markers that occur in the file (chunked, with overlap)."""
    markers = tuple(markers)
    found = set()
    overlap = max(len(m) for m in markers) - 1
    tail = b""
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(chunk_size), b""):
            window = tail + block
            for marker in markers:
                if marker not in found and marker in window:
                    found.add(marker)
            if len(found) == len(markers):
                break
            tail = window[-overlap:]
    return found


def _zip_family(path):
    try:
        with zipfile.ZipFile(path) as package:
            content_types = package.read("[Content_Types].xml")
    except (zipfile.BadZipFile, KeyError, OSError):
        return "unknown", "ZIP file without Office content types"
    for marker, family in CONTENT_TYPE_FAMILIES:
        if marker in content_types:
            return family, "Office Open XML package"
    return "unknown", "ZIP package of another type"


def identify(path):
    path = Path(path)
    expected = family_from_suffix(path)
    with open(path, "rb") as handle:
        head = handle.read(8)

    if head.startswith(ZIP_MAGIC):
        family, detail = _zip_family(path)
        return FileState(str(path), expected, family, "zip", "none", detail)

    if head == OLE_MAGIC:
        markers = OLE_RMS_MARKERS + OLE_PASSWORD_MARKERS + (OLE_ENCRYPTED_PACKAGE, OLE_LEGACY_WORD) + OLE_LEGACY_EXCEL
        found = scan_markers(path, markers)
        if any(m in found for m in OLE_RMS_MARKERS):
            return FileState(str(path), expected, expected if expected != "pdf" else "unknown", "ole", "purview",
                             "Encrypted with Microsoft Purview / Rights Management")
        if any(m in found for m in OLE_PASSWORD_MARKERS) or OLE_ENCRYPTED_PACKAGE in found:
            return FileState(str(path), expected, expected if expected != "pdf" else "unknown", "ole", "password",
                             "Encrypted with a password (not Purview)")
        if OLE_LEGACY_WORD in found:
            return FileState(str(path), expected, "word", "ole", "legacy-binary", "Legacy Word 97-2003 binary file")
        if any(m in found for m in OLE_LEGACY_EXCEL):
            return FileState(str(path), expected, "excel", "ole", "legacy-binary", "Legacy Excel 97-2003 binary file")
        return FileState(str(path), expected, "unknown", "ole", "unknown-ole", "Compound file of an unknown type")

    if head.startswith(PDF_MAGIC):
        found = scan_markers(path, (PDF_IRM_MARKER, PDF_ENCRYPT_MARKER))
        if PDF_IRM_MARKER in found:
            return FileState(str(path), expected, "pdf", "pdf", "purview",
                             "PDF protected by Microsoft Purview / Rights Management (MicrosoftIRMServices)")
        if PDF_ENCRYPT_MARKER in found:
            return FileState(str(path), expected, "pdf", "pdf", "password",
                             "PDF with standard encryption (password and/or permission flags)")
        return FileState(str(path), expected, "pdf", "pdf", "none", "PDF, not encrypted")

    return FileState(str(path), expected, "unknown", "unknown", "none", "Unrecognized file format")


def mismatch_message(state):
    """Explain a content/extension mismatch, or return None if the file is what its name says."""
    if state.family == "unknown":
        return f"{Path(state.path).name}: {state.detail}."
    if state.protection == "legacy-binary":
        return (f"{Path(state.path).name}: legacy binary file renamed with a modern extension. "
                "Open and save it in Office as a modern file first.")
    if state.extension_family != state.family:
        return (f"{Path(state.path).name}: the extension says {state.extension_family} but the content is "
                f"{state.family}. Rename it to the correct extension.")
    return None
