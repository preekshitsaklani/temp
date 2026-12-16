"""Permanent redaction of readable PDFs, driven by your own PII detector.

Only for PDFs that `detect` reports as OK (unencrypted, intact) and whose permissions allow changes.
Protected or password-encrypted PDFs are refused: this module never decrypts anything.

Your detector is a hook. Give it as "module:function"; it is called once per page with the page text
and returns what to redact, as substrings and/or (start, end) offsets into that text:

    def find_pii(page_text: str) -> list[str | tuple[int, int]]

Flow (fails closed at every step; the original is never modified):
    read bytes -> open in memory -> detector per page -> redaction annotations -> apply_redactions
    (text, image pixels and vector graphics under the boxes are removed) -> scrub hidden data ->
    save to a private staging file -> validate (pages, residual text, raw bytes, detector re-run) ->
    publish to a new file that never overwrites -> confirm the original is unchanged.
"""

import hashlib
import importlib
import os
import tempfile

from . import detect, integrity

try:
    import pymupdf
except ImportError:                                  # pragma: no cover
    pymupdf = None

MIN_TEXT_CHARS = 20          # A page with images and less text than this is probably scanned.


class RedactionError(Exception):
    pass


def load_detector(spec):
    """'package.module:function' -> callable. Your detector stays in your own code."""
    if callable(spec):
        return spec
    if not spec or ":" not in spec:
        raise RedactionError("Set 'masker' to 'module:function' (your PII detector), e.g. 'my_masker:find_pii'.")
    module_name, func_name = spec.split(":", 1)
    function = getattr(importlib.import_module(module_name), func_name, None)
    if not callable(function):
        raise RedactionError(f"{spec} is not a function.")
    return function


def _targets(text, found):
    """Detector output -> list of non-empty strings to redact."""
    targets = []
    for item in found or ():
        if isinstance(item, str):
            value = item
        elif isinstance(item, (tuple, list)) and len(item) == 2:
            start, end = int(item[0]), int(item[1])
            if not 0 <= start < end <= len(text):
                raise RedactionError(f"Detector returned an offset outside the page text: {item!r}")
            value = text[start:end]
        else:
            raise RedactionError(f"Detector returned an unsupported item of type {type(item).__name__}")
        value = value.strip()
        if value:
            targets.append(value)
    return list(dict.fromkeys(targets))


def _rects(page, value):
    """Locate a value on the page; a value split across lines is searched line by line."""
    rects = page.search_for(value)
    if rects:
        return rects
    parts = [p.strip() for p in value.splitlines() if p.strip()]
    if len(parts) > 1:
        found = [page.search_for(p) for p in parts]
        if all(found):
            return [r for group in found for r in group]
    return []


def _fingerprint(value):
    """Short hash used in reports instead of the PII itself."""
    return hashlib.sha256(value.encode("utf-8")).hexdigest()[:10]


def redact_pdf(source, destination, detector, staging_dir=None, allow_image_pages=False, audit=None):
    """Redact `source` into the new file `destination`. Returns a report dict (no PII in it)."""
    if pymupdf is None:
        raise RedactionError("Redaction needs PyMuPDF, which is not installed. pypdf cannot permanently remove "
                             "text from a page, so it is not used for redaction. Diagnose, verify, backup, "
                             "readiness and the other modes work without PyMuPDF.")
    detector = load_detector(detector)
    source, destination = os.fspath(source), os.fspath(destination)
    if os.path.abspath(source) == os.path.abspath(destination):
        raise RedactionError("Destination must be a different file; the original is never overwritten.")
    if os.path.exists(destination):
        raise RedactionError(f"{destination} already exists; it was not overwritten.")

    finding = detect.diagnose(source)
    if finding.status != "OK":
        raise RedactionError(f"Not redacted: {finding.status}. {finding.meaning} "
                             "Only readable, unencrypted PDFs can be redacted locally.")
    with open(source, "rb") as handle:
        data = handle.read()
    source_hash = hashlib.sha256(data).hexdigest()
    if source_hash != finding.sha256:
        raise RedactionError("The file changed during the check; run again.")

    doc = pymupdf.open(stream=data, filetype="pdf")
    report = {"source": source, "destination": destination, "source_sha256": source_hash,
              "pages": doc.page_count, "redactions": 0, "per_page": [], "review_pages": [],
              "source_label_ids": finding.label_ids}
    all_targets = set()
    try:
        if doc.is_encrypted:
            raise RedactionError("Not redacted: the PDF is encrypted.")
        if doc.permissions & pymupdf.PDF_PERM_MODIFY == 0:
            raise RedactionError("Not redacted: the PDF's permissions do not allow changes.")
        for page in doc:
            text = page.get_text("text")
            targets = _targets(text, detector(text))
            boxes = 0
            for value in targets:
                rects = _rects(page, value)
                if not rects:
                    raise RedactionError(f"Page {page.number + 1}: a detected item (fingerprint "
                                         f"{_fingerprint(value)}) could not be located for redaction. "
                                         "Nothing was saved.")
                for rect in rects:
                    page.add_redact_annot(rect, fill=(0, 0, 0))
                    boxes += 1
            if page.get_images(full=True) and len(text.strip()) < MIN_TEXT_CHARS:
                report["review_pages"].append(page.number + 1)
            if boxes:
                page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS,
                                      graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED,
                                      text=pymupdf.PDF_REDACT_TEXT_REMOVE)
            all_targets.update(targets)
            report["per_page"].append({"page": page.number + 1, "items": len(targets), "boxes": boxes})
            report["redactions"] += boxes
        if report["review_pages"] and not allow_image_pages:
            raise RedactionError(f"Pages {report['review_pages']} are images with little or no text "
                                 "(probably scanned); PII in images cannot be detected from text. Nothing was "
                                 "saved. Review them, or set allow_image_pages if that is acceptable.")
        # Remove hidden places PII can survive: metadata, XMP, attachments, JavaScript, hidden text, etc.
        doc.scrub(attached_files=True, clean_pages=True, embedded_files=True, hidden_text=True,
                  javascript=True, metadata=True, redactions=False, remove_links=True,
                  reset_fields=True, reset_responses=True, thumbnails=True, xml_metadata=True)
        staging = staging_dir or tempfile.gettempdir()
        os.makedirs(staging, exist_ok=True)
        handle, staged = tempfile.mkstemp(suffix=".pdf", prefix="redacted-", dir=staging)
        os.close(handle)
        try:
            doc.save(staged, garbage=4, deflate=True, clean=True)
            doc.close()
            validate(staged, report["pages"], all_targets, detector)
            integrity.publish(staged, destination)
        finally:
            integrity._remove_quietly(staged)
    finally:
        if not doc.is_closed:
            doc.close()

    if integrity.sha256_file(source) != source_hash:
        raise RedactionError("The original changed during redaction (by another program); check it.")
    report["destination_sha256"] = integrity.sha256_file(destination)
    report["classification"] = ("UNLABELED: metadata was scrubbed, so no sensitivity label is carried over. "
                                "Apply the approved label through a supported route before sharing.")
    if audit:
        audit.write("redact", source=source, destination=destination, source_sha256=source_hash,
                    destination_sha256=report["destination_sha256"], pages=report["pages"],
                    redactions=report["redactions"])
    return report


def validate(path, expected_pages, targets, detector):
    """Prove the redacted file opens cleanly and that no detected item survives anywhere."""
    with open(path, "rb") as handle:
        data = handle.read()
    finding = detect.diagnose(path)
    if finding.status != "OK":
        raise RedactionError(f"Redacted output failed the structure check: {finding.status} {finding.evidence}")
    doc = pymupdf.open(stream=data, filetype="pdf")
    try:
        if doc.page_count != expected_pages:
            raise RedactionError(f"Page count changed: {expected_pages} -> {doc.page_count}")
        full_text = []
        for page in doc:
            text = page.get_text("text")
            full_text.append(text)
            leftover = _targets(text, detector(text))
            if leftover:
                raise RedactionError(f"Page {page.number + 1}: the detector still finds "
                                     f"{len(leftover)} item(s) after redaction")
            if any(a.type[0] == pymupdf.PDF_ANNOT_REDACT for a in page.annots() or ()):
                raise RedactionError(f"Page {page.number + 1}: unapplied redaction annotations remain")
        joined = "\n".join(full_text)
        blobs = [data]                                  # Raw file, every decompressed stream, every object.
        for xref in range(1, doc.xref_length()):
            try:
                blobs.append(doc.xref_object(xref).encode("latin-1", "replace"))
                if doc.xref_is_stream(xref):
                    blobs.append(doc.xref_stream(xref) or b"")
            except Exception:
                continue
        for value in targets:
            if value in joined:
                raise RedactionError(f"A redacted item (fingerprint {_fingerprint(value)}) is still in the text")
            needles = (value.encode("utf-8"), value.encode("utf-16-be"))
            if any(needle in blob for blob in blobs for needle in needles):
                raise RedactionError(f"A redacted item (fingerprint {_fingerprint(value)}) is still in the file data")
    finally:
        doc.close()
