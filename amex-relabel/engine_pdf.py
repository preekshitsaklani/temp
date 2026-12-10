"""PDF handling: decide what is permitted, and redact PII in PDFs that the user is allowed to modify.

Decision table (see README, "PDF feasibility"):

  Purview / RMS-protected PDF ("This file is protected by Microsoft Purview Information Protection")
      BLOCKED. The content is encrypted for the Rights Management service. Only Microsoft's
      clients and the MIP SDK (C++/.NET/Java, no Python) can decrypt it, and a program without
      a user interface may only extract content when the user holds the OWNER or EXTRACT
      usage right. View and Print rights don't permit extracting or rewriting the content. The
      tool reports exactly what is needed and doesn't open the file.

  PDF with standard encryption (password / permission flags)
      Processed only if (a) it opens without a password, or with the user password you supply,
      AND (b) its permission flags allow both modifying and copying content, or you supply the
      owner password. Otherwise BLOCKED. (PDF libraries can technically ignore permission
      flags. This tool enforces them, as Microsoft's access-check guidance requires of applications.)

  Unprotected PDF
      Redacted with PyMuPDF's true redaction: the text under each redaction is removed from the
      page content, not just covered. Annotations, form fields, links, attachments, JavaScript,
      metadata, XMP, bookmarks and hidden text are removed. Then the output is reopened and rescanned.

A PDF can't be given a sensitivity label from Python. The redacted PDF is published as
<name>_Masked.pdf and reported as "needs label". Apply the label with the Purview client,
in SharePoint/OneDrive, or create the PDF from the sanitized Word/Excel file (Office's
Save as PDF inherits the label).

PyMuPDF is licensed under AGPL-3.0 (commercial licenses from Artifex). Check this with your
legal/procurement team before you deploy it.
"""

from __future__ import annotations

import logging
import re

from pii_rules import merge_counts

log = logging.getLogger("relabel.pdf")

PURVIEW_REQUIREMENTS = (
    "This PDF is protected by Microsoft Purview / Rights Management. Python can't decrypt it, and doing it "
    "any other way would bypass the protection. Supported routes, each needing an enterprise decision: "
    "(1) Mask the source Word/Excel file with this tool, then use Office 'Save as PDF', which inherits "
    "the label; "
    "(2) ask the document owner or your Purview administrator to grant you the EXTRACT (Copy) or OWNER "
    "(Full Control) usage right, or to relabel it, then use the Purview client or Office to save a copy you "
    "can process; "
    "(3) for automation at scale, a .NET or C++ service built on the Microsoft Information Protection (MIP) SDK, "
    "with an Entra ID app registration granted 'Azure Rights Management Services - user_impersonation' and "
    "'Microsoft Information Protection Sync Service - UnifiedPolicy.User.Read' with admin consent. That "
    "service may still only decrypt content when the signed-in user holds OWNER or EXTRACT. "
    "View and Print rights don't permit extracting content."
)


class PdfBlocked(Exception):
    """The PDF must not be processed automatically. The message says what is needed."""


def require_pymupdf():
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf  # Older PyMuPDF releases.
        except ImportError:
            raise PdfBlocked("PDF redaction needs PyMuPDF. Install it into this Python interpreter "
                             "(see README, 'Install'), or leave PDFs out of this run.") from None
    return pymupdf


def permission_names(pymupdf, permissions):
    names = {"PRINT": pymupdf.PDF_PERM_PRINT, "MODIFY": pymupdf.PDF_PERM_MODIFY, "COPY": pymupdf.PDF_PERM_COPY,
             "ANNOTATE": pymupdf.PDF_PERM_ANNOTATE, "FORM": pymupdf.PDF_PERM_FORM,
             "ACCESSIBILITY": pymupdf.PDF_PERM_ACCESSIBILITY, "ASSEMBLE": pymupdf.PDF_PERM_ASSEMBLE}
    return sorted(name for name, bit in names.items() if permissions & bit)


def open_authorized(pymupdf, path, protection, user_password=None, owner_password=None):
    """Open the PDF only as far as its own security settings allow. Returns (doc, access_dict)."""
    if protection == "purview":
        raise PdfBlocked(PURVIEW_REQUIREMENTS)
    document = pymupdf.open(path)
    try:
        if not document.is_pdf:
            raise PdfBlocked("The file is not a PDF document.")
        access = {"encrypted": protection == "password", "authenticated_as": "none"}
        if document.needs_pass:
            if not user_password:
                raise PdfBlocked("The PDF needs a password to open. Run with --pdf-password-prompt (IDE: "
                                 "pdf_password_prompt=True) and enter the password you were given, or ask the owner "
                                 "for an unprotected copy.")
            result = document.authenticate(user_password)
            if not result:
                raise PdfBlocked("The PDF password was not accepted.")
            access["authenticated_as"] = "owner" if result & 4 else "user"
        permissions = document.permissions
        access["permissions"] = permission_names(pymupdf, permissions)
        if protection == "password" and access["authenticated_as"] != "owner":
            missing = [name for name, bit in (("MODIFY", pymupdf.PDF_PERM_MODIFY), ("COPY", pymupdf.PDF_PERM_COPY))
                       if not permissions & bit]
            if missing and owner_password:
                result = document.authenticate(owner_password)
                if result & 4:
                    access["authenticated_as"] = "owner"
                    missing = []
                else:
                    raise PdfBlocked("The owner password was not accepted.")
            if missing:
                raise PdfBlocked(
                    f"The PDF's security settings don't allow {' and '.join(missing)} (it allows: "
                    f"{', '.join(access['permissions']) or 'nothing'}). Printing permission doesn't allow "
                    "rewriting the content. Ask the owner for the owner password or an unprotected copy."
                )
        return document, access
    except BaseException:
        document.close()
        raise


def page_text_with_boxes(page):
    """Text of the page and the box of each character, from PyMuPDF's 'rawdict' output.

    Lines in a block are joined with a space; blocks are separated by a newline.
    """
    text, boxes = [], []
    for block in page.get_text("rawdict")["blocks"]:
        if block.get("type") != 0:
            continue
        for line_index, line in enumerate(block["lines"]):
            if line_index:
                text.append(" ")
                boxes.append(None)
            for span in line["spans"]:
                for char in span["chars"]:
                    text.append(char["c"])
                    boxes.append(char["bbox"])
        text.append("\n")
        boxes.append(None)
    return "".join(text), boxes


def finding_rects(pymupdf, boxes, start, end):
    """One rectangle per line segment covered by a finding."""
    rects, current = [], None
    for box in boxes[start:end]:
        if box is None:
            if current is not None:
                rects.append(current)
                current = None
            continue
        rect = pymupdf.Rect(box)
        if current is not None and abs(rect.y0 - current.y0) < 1 and abs(rect.y1 - current.y1) < 1:
            current |= rect
        else:
            if current is not None:
                rects.append(current)
            current = rect
    if current is not None:
        rects.append(current)
    return rects


def redact_document(pymupdf, document, rules, fill_text=False):
    """Mark and apply redactions on every page, and remove the PDF's other text carriers."""
    counts, actions = {}, []
    image_policy = rules.policy("pdf_images")
    images_seen = 0
    for page in document:
        # Annotations and form fields hold text outside the page content. Remove them first.
        for widget in list(page.widgets()):
            page.delete_widget(widget)
        for annot in list(page.annots()):
            page.delete_annot(annot)
        text, boxes = page_text_with_boxes(page)
        for finding in rules.find(text):
            for rect in finding_rects(pymupdf, boxes, finding.start, finding.end):
                if fill_text:
                    page.add_redact_annot(rect, text=rules.replacement(finding.kind), fontsize=6, fill=(0, 0, 0),
                                          text_color=(1, 1, 1), cross_out=False)
                else:
                    page.add_redact_annot(rect, fill=(0, 0, 0), cross_out=False)
            merge_counts(counts, {finding.kind: 1})
        images = page.get_images(full=True)
        images_seen += len(images)
        if images and image_policy == "remove":
            for image in images:
                for rect in page.get_image_rects(image[0]):
                    page.add_redact_annot(rect, fill=(1, 1, 1), cross_out=False)
        page.apply_redactions(
            images=pymupdf.PDF_REDACT_IMAGE_REMOVE if image_policy == "remove" else pymupdf.PDF_REDACT_IMAGE_PIXELS,
            graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED,
            text=pymupdf.PDF_REDACT_TEXT_REMOVE,
        )
    if images_seen and image_policy == "fail":
        raise PdfBlocked(f"The PDF contains {images_seen} image(s). Text inside images (scans, signatures, "
                         "screenshots) can't be found without OCR. Set policies.pdf_images to 'remove', or "
                         "review them and set 'allow'.")
    document.scrub(attached_files=True, clean_pages=True, embedded_files=True, hidden_text=True, javascript=True,
                   metadata=True, redactions=True, redact_images=0, remove_links=True, reset_fields=True,
                   reset_responses=True, thumbnails=True, xml_metadata=True)
    document.set_toc([])
    for name in list(document.embfile_names()):
        document.embfile_del(name)
    actions.append("Removed annotations, form fields, links, attachments, JavaScript, metadata, XMP, bookmarks.")
    if images_seen and image_policy == "remove":
        actions.append(f"Removed {images_seen} image(s).")
    return counts, actions


_LITERAL_STRING = re.compile(rb"\((?:\\.|[^\\)])*\)", re.DOTALL)
_HEX_STRING = re.compile(rb"<([0-9A-Fa-f\s]+)>")


def object_strings(source):
    """The string values in a PDF object's source (literal and hex strings), decoded.

    Only strings are scanned: numbers in arrays (font widths, coordinates) would look like
    phone numbers and block clean files.
    """
    data = source.encode("latin-1", errors="replace")
    for match in _LITERAL_STRING.finditer(data):
        yield match.group()[1:-1].decode("latin-1", errors="replace")
    for match in _HEX_STRING.finditer(data):
        digits = re.sub(rb"\s", b"", match.group(1))
        if len(digits) % 2:
            digits += b"0"
        raw = bytes.fromhex(digits.decode())
        if raw.startswith(b"\xfe\xff"):
            yield raw[2:].decode("utf-16-be", errors="replace")
        else:
            yield raw.decode("latin-1", errors="replace")


def validate_document(pymupdf, document, rules):
    """Rescan the saved PDF. Returns a list of problems (empty = clean)."""
    problems = []
    image_policy = rules.policy("pdf_images")
    for number, page in enumerate(document, 1):
        texts = [page.get_text("text"), page_text_with_boxes(page)[0]]
        kinds = {f.kind for text in texts for f in rules.find(text)}
        problems += [f"page {number}: {kind}" for kind in sorted(kinds)]
        if list(page.annots()) or list(page.widgets()):
            problems.append(f"page {number}: annotations or form fields are still present")
        if page.get_images() and image_policy != "allow":
            problems.append(f"page {number}: images are still present")
    if document.embfile_count():
        problems.append("embedded files are still present")
    metadata = {k: v for k, v in (document.metadata or {}).items() if v and k not in {"format", "encryption"}}
    for key, value in metadata.items():
        problems += [f"metadata {key}: {f.kind}" for f in rules.find(str(value))]
    if document.get_toc():
        problems.append("bookmarks are still present")
    # Strings left in any PDF object (e.g. names, defaults, info dictionary).
    for xref in range(1, document.xref_length()):
        try:
            source = document.xref_object(xref, compressed=True)
        except Exception:
            continue
        kinds = {f.kind for text in object_strings(source) for f in rules.find(text)}
        problems += [f"PDF object {xref}: {kind}" for kind in sorted(kinds)]
    return problems


def sanitize_pdf(source, staging_output, protection, rules, user_password=None, owner_password=None,
                 fill_text=False):
    """Redact source into staging_output (unencrypted). Raises PdfBlocked when not permitted."""
    if protection == "purview":
        raise PdfBlocked(PURVIEW_REQUIREMENTS)  # Decided before any PDF library is involved.
    pymupdf = require_pymupdf()
    document, access = open_authorized(pymupdf, str(source), protection, user_password, owner_password)
    try:
        counts, actions = redact_document(pymupdf, document, rules, fill_text)
        document.save(str(staging_output), garbage=4, deflate=True, clean=True, encryption=pymupdf.PDF_ENCRYPT_NONE)
    finally:
        document.close()
    check = pymupdf.open(str(staging_output))
    try:
        if check.needs_pass or check.is_encrypted:
            raise PdfBlocked("The redacted PDF unexpectedly requires a password. Nothing was published.")
        problems = validate_document(pymupdf, check, rules)
        pages = check.page_count
    finally:
        check.close()
    return {"access": access, "masked": dict(sorted(counts.items())), "actions": actions,
            "problems": problems, "pages": pages}


def pdf_label_metadata(path, label_id):
    """Best-effort check: does the PDF's metadata mention the label GUID? (Office-exported PDFs carry it.)"""
    try:
        pymupdf = require_pymupdf()
    except PdfBlocked:
        return "not checked (PyMuPDF not installed)"
    document = pymupdf.open(str(path))
    try:
        if document.needs_pass:
            return "not checked (PDF is encrypted)"
        texts = [str(v) for v in (document.metadata or {}).values() if v]
        texts.append(document.get_xml_metadata() or "")
        info = document.pdf_trailer() or ""
        texts.append(info)
        for xref in range(1, document.xref_length()):
            try:
                texts.append(document.xref_object(xref, compressed=True))
            except Exception:
                continue
        found = any(label_id.lower() in text.lower() for text in texts)
    finally:
        document.close()
    return "label ID found in PDF metadata" if found else "label ID not found in PDF metadata (verify in Edge or Acrobat)"
