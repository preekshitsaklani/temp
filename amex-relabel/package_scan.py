"""Independent validation of an unencrypted Office Open XML output (.xlsx/.docx/...), read-only.

Excel and Word validate their own masking through COM. This second check reads the
saved package's XML directly with Python's zipfile, so it also sees what Office's
object model doesn't show: shared strings, comment parts, chart caches, pivot cache
records, document properties, custom XML, alternative text and hyperlink targets.

It only runs on the unencrypted output that is about to be published. It never
touches the protected source.
Findings report the part name and the PII kind; matched text is never returned or logged.
"""

from __future__ import annotations

import html
from pathlib import PurePosixPath
import re
import zipfile

# Closing tags that end a unit of text. Other tags are removed without a gap, so Word runs
# split inside one word ("Jo" + "hn@...") still read as one string.
_BREAK_TAGS = re.compile(
    r"</(?:w:p|w:tc|w:tr|w:footnote|w:endnote|w:comment|si|c|row|is|v|f|a:p|text|definedName|"
    r"cp:\w+|dc:\w+|dcterms:\w+|vt:\w+|property|t:\w+)>|<w:(?:tab|br|cr)\b[^>]*/>|<br\s*/>",
    re.IGNORECASE,
)
_TAG = re.compile(r"<[^>]*>")
_ATTRIBUTE_NAMES_TO_SCAN = {"Target", "display", "tooltip", "w:tooltip", "descr", "title", "w:author", "author"}
_ATTRIBUTE = re.compile(r'\b([\w:]+)="([^"]*)"')

# Printer device settings Excel stores with page setup: not document content.
IGNORED_BINARY_FOLDERS = ("/printersettings/",)
MACRO_PARTS = ("vbaProject.bin",)
LABEL_PROPERTY = re.compile(r"MSIP_Label_[0-9a-fA-F-]{36}_\w+")
XML_SUFFIXES = (".xml", ".rels", ".vml")


def part_text(xml):
    text = _BREAK_TAGS.sub("\n", xml)
    text = _TAG.sub("", text)
    return html.unescape(text)


def attribute_texts(xml):
    for name, value in _ATTRIBUTE.findall(xml):
        if name in _ATTRIBUTE_NAMES_TO_SCAN and value:
            yield html.unescape(value)


def scan_package(path, rules, max_part_bytes=200 * 1024 * 1024):
    """Return {"findings": [{"part", "kind", "count"}], "binary_parts": [...], "macro_parts": [...]}."""
    findings, binary_parts, macro_parts = [], [], []
    with zipfile.ZipFile(path) as package:
        for info in package.infolist():
            name = info.filename
            if info.is_dir():
                continue
            lowered = "/" + name.lower()
            if PurePosixPath(name).name in MACRO_PARTS:
                macro_parts.append(name)
                continue
            if not lowered.endswith(XML_SUFFIXES):
                if not any(folder in lowered for folder in IGNORED_BINARY_FOLDERS):
                    binary_parts.append(name)
                continue
            if info.file_size > max_part_bytes:
                findings.append({"part": name, "kind": "UNSCANNED_LARGE_PART", "count": 1})
                continue
            xml = package.read(name).decode("utf-8", errors="replace")
            if name == "docProps/custom.xml":
                # Label metadata (MSIP_Label_<GUID>_*) is managed by Office. Its names are not PII.
                xml = LABEL_PROPERTY.sub("", xml)
            counts = {}
            for text in [part_text(xml), *attribute_texts(xml)]:
                for finding in rules.find(text):
                    counts[finding.kind] = counts.get(finding.kind, 0) + 1
            findings.extend({"part": name, "kind": kind, "count": count} for kind, count in sorted(counts.items()))
    return {"findings": findings, "binary_parts": sorted(binary_parts), "macro_parts": sorted(macro_parts)}


def summarize(result, rules):
    """Turn a scan result into blocking problems, applying the embedded-content policy."""
    problems = [f"{item['part']}: {item['count']} x {item['kind']}" for item in result["findings"]]
    embedded_policy = rules.policy("embedded_content")
    unscannable = result["binary_parts"]
    if unscannable and embedded_policy != "allow":
        problems.append(
            f"{len(unscannable)} binary part(s) (pictures, embedded objects) can't be checked for PII: "
            + ", ".join(unscannable[:10]) + (" ..." if len(unscannable) > 10 else "")
        )
    if result["macro_parts"] and embedded_policy != "allow":
        problems.append("The file contains a VBA macro project, which can't be checked for PII.")
    return problems
