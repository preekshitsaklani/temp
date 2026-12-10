"""PII detection and masking rules, shared by the Excel, Word and PDF engines.

Pure Python: no Office or PDF library needed, so it can be unit-tested anywhere.
The same rules mask the content and then validate the result.

Rule-based detection finds structured PII reliably: email addresses, SSN-format
numbers, payment card numbers (Luhn-checked) and phone numbers. Excel columns are
also masked by header name (e.g. "Full Name", "Address", "Date of Birth").
Free-text person names and addresses in prose can't be found reliably by rules:
plug in your existing masking logic with "custom_detector" (see masking.example.json).

Security: Finding objects hold positions and kinds. Nothing here logs matched text.
"""

from __future__ import annotations

from dataclasses import dataclass
import importlib
import json
from pathlib import Path
import re

DEFAULT_REPLACEMENTS = {
    "EMAIL": "[EMAIL]",
    "SSN": "[SSN]",
    "CARD": "[CARD]",
    "PHONE": "[PHONE]",
    "NAME": "[NAME]",
    "ADDRESS": "[ADDRESS]",
    "DOB": "[DOB]",
    "ACCOUNT": "[ACCOUNT]",
    "PII": "[PII]",
}

DEFAULT_COLUMN_HEADERS = {
    "NAME": r"^(full\s*|customer\s*|cardholder\s*|middle\s*|first\s*|last\s*)?name$|^surname$|^cardholder$",
    "EMAIL": r"e-?mail",
    "PHONE": r"phone|mobile|\bcell\b|telephone|^tel\b|\bfax\b",
    "SSN": r"\bssn\b|social\s*security|\btax\s*id\b|\bt?itin\b",
    "CARD": r"card\s*(number|no\.?|num|#)|\bpan\b|credit\s*card",
    "ACCOUNT": r"account\s*(number|no\.?|num|#)|\bacct\b",
    "ADDRESS": r"address|street|\bcity\b|\bzip\b|postal|post\s*code",
    "DOB": r"\bdob\b|date\s*of\s*birth|birth\s*date|birthday",
}

DEFAULT_POLICIES = {
    "comments": "remove",             # remove | mask   (Word comments, Excel notes; Excel threaded comments are always removed)
    "embedded_content": "fail",       # fail | remove | allow   (pictures, OLE objects, Word charts, media, macros)
    "tracked_changes": "fail",        # fail | accept   (Word: deleted text in revisions still contains PII)
    "pivot_caches": "fail",           # fail | refresh   (Excel pivot caches hold a copy of the source data)
    "data_model": "fail",             # fail | allow   (Excel Power Pivot data can't be masked by this tool)
    "external_connections": "fail",   # fail | warn   (a refresh could bring unmasked data back)
    "pdf_images": "fail",             # fail | remove | allow   (text in images can't be detected without OCR)
    "remove_personal_information": True,
}

PRIORITY = {"CARD": 0, "SSN": 1, "EMAIL": 2, "PHONE": 3}  # Lower wins on overlapping matches.

_EMAIL = re.compile(r"(?<![\w.+-])[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}(?![\w-])")
_SSN = re.compile(r"(?<![\d-])\d{3}[- ]\d{2}[- ]\d{4}(?![\d-])")
_SSN_PLAIN = re.compile(r"(?<!\d)\d{9}(?!\d)")
_CARD = re.compile(r"(?<![\d-])\d(?:[ -]?\d){12,18}(?![\d-])")
_PHONE = re.compile(r"(?<![\w(])(?:\+?1[ .-]?)?(?:\(\d{3}\)[ .-]?|\d{3}[ .-])\d{3}[ .-]\d{4}(?!\d)")


def luhn_valid(digits):
    total, parity = 0, len(digits) % 2
    for index, char in enumerate(digits):
        value = ord(char) - 48
        if index % 2 == parity:
            value *= 2
            if value > 9:
                value -= 9
        total += value
    return total % 10 == 0


@dataclass(frozen=True)
class Finding:
    kind: str
    start: int
    end: int


class PiiRules:
    def __init__(self, config=None):
        config = config or {}
        self.replacements = dict(DEFAULT_REPLACEMENTS, **config.get("replacements", {}))
        self.strategies = config.get("strategies", {})          # kind -> "token" | "partial"
        self.detect_plain_ssn = bool(config.get("detect_unformatted_ssn", False))
        headers = config.get("column_headers", DEFAULT_COLUMN_HEADERS)
        self.column_headers = [(kind, re.compile(pattern, re.IGNORECASE)) for kind, pattern in headers.items()]
        self.custom_patterns = [
            (item["kind"].upper(), re.compile(item["pattern"], re.IGNORECASE if item.get("ignore_case") else 0))
            for item in config.get("custom_patterns", [])
        ]
        self.custom_detector = _load_callable(config.get("custom_detector"))
        self.policies = dict(DEFAULT_POLICIES, **config.get("policies", {}))
        self.tokens = frozenset(self.replacements.values())

    @classmethod
    def load(cls, path=None):
        if not path:
            return cls()
        try:
            return cls(json.loads(Path(path).read_text(encoding="utf-8-sig")))
        except FileNotFoundError:
            raise ValueError(f"Masking configuration file is missing: {path}") from None
        except (ValueError, KeyError, re.error) as error:
            raise ValueError(f"Masking configuration is invalid ({path}): {error}") from error

    # ----- detection -------------------------------------------------------
    def find(self, text):
        """Return non-overlapping findings in text order."""
        if not text or not isinstance(text, str):
            return []
        candidates = []
        candidates += [Finding("EMAIL", m.start(), m.end()) for m in _EMAIL.finditer(text)]
        candidates += [Finding("SSN", m.start(), m.end()) for m in _SSN.finditer(text)]
        if self.detect_plain_ssn:
            candidates += [Finding("SSN", m.start(), m.end()) for m in _SSN_PLAIN.finditer(text)]
        for match in _CARD.finditer(text):
            digits = re.sub(r"\D", "", match.group())
            if 13 <= len(digits) <= 19 and luhn_valid(digits):
                candidates.append(Finding("CARD", match.start(), match.end()))
        candidates += [Finding("PHONE", m.start(), m.end()) for m in _PHONE.finditer(text)]
        for kind, pattern in self.custom_patterns:
            candidates += [Finding(kind, m.start(), m.end()) for m in pattern.finditer(text) if m.end() > m.start()]
        if self.custom_detector:
            for start, end, kind in self.custom_detector(text):
                if 0 <= start < end <= len(text):
                    candidates.append(Finding(str(kind).upper(), start, end))
        candidates.sort(key=lambda f: (f.start, PRIORITY.get(f.kind, 9), -(f.end - f.start)))
        chosen = []
        for finding in candidates:
            if chosen and finding.start < chosen[-1].end:
                last = chosen[-1]
                longer = (finding.end - finding.start) > (last.end - last.start)
                if longer and PRIORITY.get(finding.kind, 9) <= PRIORITY.get(last.kind, 9):
                    chosen[-1] = finding
                continue
            chosen.append(finding)
        return chosen

    def number_kind(self, value):
        """Numeric cells: only Luhn-valid card numbers are detected without a header rule."""
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return None
        if isinstance(value, float) and not value.is_integer():
            return None
        digits = str(int(value))
        if 13 <= len(digits) <= 19 and luhn_valid(digits):
            return "CARD"
        return None

    def header_kind(self, header):
        if not isinstance(header, str):
            return None
        text = " ".join(header.strip().split())
        for kind, pattern in self.column_headers:
            if pattern.search(text):
                return kind
        return None

    # ----- masking ---------------------------------------------------------
    def replacement(self, kind, original=""):
        strategy = self.strategies.get(kind, "token")
        if strategy == "partial" and kind in {"CARD", "SSN", "PHONE", "ACCOUNT"}:
            digits = re.sub(r"\D", "", original)
            if len(digits) >= 8:
                return f"{self.replacements.get(kind, '[PII]')[:-1]}-{digits[-4:]}]"
        return self.replacements.get(kind, self.replacements["PII"])

    def mask_text(self, text):
        """Return (masked_text, {kind: count}). Text without findings is returned unchanged."""
        findings = self.find(text)
        if not findings:
            return text, {}
        parts, counts, position = [], {}, 0
        for finding in findings:
            parts.append(text[position:finding.start])
            parts.append(self.replacement(finding.kind, text[finding.start:finding.end]))
            counts[finding.kind] = counts.get(finding.kind, 0) + 1
            position = finding.end
        parts.append(text[position:])
        return "".join(parts), counts

    def replacement_map(self, text):
        """Distinct matched strings -> replacement, for engines that use find-and-replace (Word, PDF)."""
        mapping, counts = {}, {}
        for finding in self.find(text):
            original = text[finding.start:finding.end]
            mapping.setdefault(original, (finding.kind, self.replacement(finding.kind, original)))
            counts[finding.kind] = counts.get(finding.kind, 0) + 1
        return mapping, counts

    def is_masked_value(self, value):
        return value in (None, "") or (isinstance(value, str) and value.strip() in self.tokens) or \
            (isinstance(value, str) and bool(re.fullmatch(r"\[[A-Z]+(-\d{4})?\]", value.strip())))

    def policy(self, name):
        return self.policies.get(name, DEFAULT_POLICIES.get(name))


def merge_counts(total, counts):
    for kind, count in counts.items():
        total[kind] = total.get(kind, 0) + count
    return total


def _load_callable(spec):
    """'module:function' -> callable(text) returning iterable of (start, end, kind)."""
    if not spec:
        return None
    module_name, _, function_name = str(spec).partition(":")
    if not module_name or not function_name:
        raise ValueError("custom_detector must look like 'module_name:function_name'")
    function = getattr(importlib.import_module(module_name), function_name)
    if not callable(function):
        raise ValueError(f"custom_detector {spec} is not callable")
    return function


def column_letter(index):
    """1 -> A, 27 -> AA (for audit locations)."""
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters
