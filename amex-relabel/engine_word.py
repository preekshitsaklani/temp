"""Mask PII in a Word document through Word's object model (COM). Runs inside the Word STA thread.

The document is the encrypted staging copy, opened by desktop Word under the user's
own identity. Word decrypts it in memory with the user's usage rights (Allow Macros/OBJMODEL
and Edit are required). This code never handles the encrypted bytes.

Covered:
  * every story: body, tables, headers and footers (first/odd/even, all sections),
    footnotes, endnotes, text boxes and frames, comments (when kept)
  * shapes in the body and in headers/footers (text and alt text), inline-shape alt text
  * fields whose code or result contains PII (unlinked to plain text, then masked), hyperlinks
  * hidden text (searched with hidden text shown)
  * comments (removed by default), document properties, document variables,
    "remove personal information on save" (label metadata is never touched)
Blocked by policy (fail-closed): editing restrictions (Restrict Editing), tracked changes
(deleted text still holds PII; set tracked_changes to "accept" to accept them), pictures,
charts and embedded objects (set embedded_content to "remove" or review and "allow"), macros.

Masking is done with Word's own Find/Replace on each story range, so the formatting around
the masked text is kept. Track Changes is switched off first so that no deleted PII stays in a revision.
"""

from __future__ import annotations

import logging

from engine_excel import Blocked, Report, _optional, items
from pii_rules import merge_counts

log = logging.getLogger("relabel.word")

WD_NO_PROTECTION = -1
WD_FIND_STOP = 0
WD_REPLACE_ALL = 2
WD_HEADER_FOOTER_PRIMARY = 1
MSO_GROUP = 6
MSO_PROPERTY_TYPE_STRING = 4
LABEL_PROPERTY_PREFIX = "MSIP_Label_"
FIND_TEXT_LIMIT = 255   # Word's Find text limit
MAX_STORIES = 10000
BINARY_SHAPE_TYPES = {
    3: "chart (with embedded workbook)", 7: "embedded OLE object", 10: "linked OLE object", 11: "linked picture",
    12: "ActiveX control", 13: "picture", 16: "media", 22: "ink", 23: "ink comment", 26: "web video",
    27: "Office add-in", 28: "graphic (SVG)", 29: "linked graphic", 30: "3D model", 31: "linked 3D model",
}
BINARY_INLINE_TYPES = {
    1: "embedded OLE object", 2: "linked OLE object", 3: "picture", 4: "linked picture", 5: "ActiveX control",
    7: "picture line", 8: "linked picture line", 9: "picture bullet", 12: "chart (with embedded workbook)",
    16: "web video", 17: "graphic (SVG)", 18: "linked graphic", 19: "3D model", 20: "linked 3D model",
}
BUILTIN_TEXT_PROPERTIES = ("Title", "Subject", "Author", "Keywords", "Comments", "Last author",
                           "Category", "Manager", "Company", "Hyperlink base")


def find_escape(text):
    return text.replace("^", "^^")


class WordEngine:
    name = "Word"

    def __init__(self, rules):
        self.rules = rules

    # ------------------------------------------------------------------ preflight
    def preflight(self, document):
        report = Report()
        problems = []
        if document.ProtectionType != WD_NO_PROTECTION:
            problems.append("The document has editing restrictions (Restrict Editing). Ask its owner to "
                            "remove them in Word; this tool doesn't remove protection.")
        revisions = document.Revisions.Count
        if revisions and self.rules.policy("tracked_changes") != "accept":
            problems.append(f"The document has {revisions} tracked change(s); deleted text in them can still "
                            "contain PII. Accept or reject them in Word, or set policies.tracked_changes to 'accept'.")
        if self.rules.policy("embedded_content") == "fail":
            found = self._binary_objects(document)
            if found:
                problems.append(f"The document contains {len(found)} picture(s), chart(s) or embedded object(s) "
                                f"({', '.join(sorted(set(found)))}) that can't be checked for PII. Set "
                                "policies.embedded_content to 'remove', or review them and set 'allow'.")
            if _optional(report, "macros", lambda: document.HasVBProject):
                problems.append("The document contains macros, which can't be checked for PII.")
        if problems:
            raise Blocked(" ".join(problems))
        return report

    def _binary_objects(self, document):
        found = [BINARY_SHAPE_TYPES[s.Type] for s in self._all_shapes(document) if s.Type in BINARY_SHAPE_TYPES]
        found += [BINARY_INLINE_TYPES[s.Type] for s in items(document.InlineShapes) if s.Type in BINARY_INLINE_TYPES]
        return found

    # ------------------------------------------------------------------ mask
    def mask(self, app, document):
        report = Report()
        rules = self.rules
        document.TrackRevisions = False
        if document.Revisions.Count and rules.policy("tracked_changes") == "accept":
            document.Revisions.AcceptAll()
            report.actions.append("Accepted all tracked changes.")
        self._show_hidden_text(document, report)
        if document.Comments.Count and rules.policy("comments") == "remove":
            count = document.Comments.Count
            document.DeleteAllComments()
            report.actions.append(f"Removed {count} comment(s).")
        self._mask_hyperlinks(document, report)
        if rules.policy("embedded_content") == "remove":
            self._remove_binary_objects(document, report)
        stories = 0
        for story in self._stories(document):
            self._unlink_pii_fields(story, report)
            self._replace_in_range(story, report)
            stories += 1
        for shape in self._all_shapes(document):
            self._mask_shape(shape, report)
        for inline in items(document.InlineShapes):
            self._mask_attribute(inline, "AlternativeText", report)
            self._mask_attribute(inline, "Title", report)
        self._mask_properties(document, report)
        if rules.policy("remove_personal_information"):
            document.RemovePersonalInformation = True
            report.actions.append("Set 'remove personal information from file properties on save'.")
        report.actions.append(f"Searched {stories} story range(s).")
        return report

    def _show_hidden_text(self, document, report):
        def show():
            document.ActiveWindow.View.ShowHiddenText = True
        _optional(report, "hidden text display", show)

    def _stories(self, document):
        """Every story range, following NextStoryRange (headers per section, linked text boxes)."""
        count = 0
        for story in document.StoryRanges:
            while story is not None and count < MAX_STORIES:
                yield story
                count += 1
                story = story.NextStoryRange

    def _story_text(self, story):
        try:
            mode = story.TextRetrievalMode
            mode.IncludeHiddenText = True
            mode.IncludeFieldCodes = False
        except Exception:
            pass
        return story.Text or ""

    def _unlink_pii_fields(self, text_range, report):
        unlinked = 0
        for field in items(text_range.Fields):
            code = _range_text(field, "Code")
            result = _range_text(field, "Result")
            counts = merge_counts(dict(self.rules.mask_text(code)[1]), self.rules.mask_text(result)[1])
            if counts:
                field.Unlink()  # The field becomes its result text, which is masked next.
                unlinked += 1
        if unlinked:
            report.actions.append(f"Converted {unlinked} field(s) containing PII to plain text.")

    def _replace_in_range(self, text_range, report):
        mapping, counts = self.rules.replacement_map(self._story_text(text_range))
        if not mapping:
            return
        for original, (_, replacement) in mapping.items():
            if len(original) > FIND_TEXT_LIMIT:
                report.warnings.append("A PII value longer than Word's Find limit was skipped; validation will flag it.")
                continue
            target = text_range.Duplicate
            find = target.Find
            find.ClearFormatting()
            find.Replacement.ClearFormatting()
            find.Execute(
                find_escape(original),     # FindText
                True,                      # MatchCase
                False,                     # MatchWholeWord
                False,                     # MatchWildcards
                False,                     # MatchSoundsLike
                False,                     # MatchAllWordForms
                True,                      # Forward
                WD_FIND_STOP,              # Wrap
                False,                     # Format
                find_escape(replacement),  # ReplaceWith
                WD_REPLACE_ALL,            # Replace
            )
        report.masked(counts)

    def _mask_hyperlinks(self, document, report):
        removed = 0
        for link in items(document.Hyperlinks):
            counts = {}
            for attribute in ("Address", "SubAddress", "ScreenTip", "TextToDisplay"):
                merge_counts(counts, self.rules.mask_text(_safe_text(link, attribute))[1])
            if counts:
                link.Delete()  # Removes the link; its display text is masked with the story.
                removed += 1
        if removed:
            report.actions.append(f"Removed {removed} hyperlink(s) that contained PII.")

    def _all_shapes(self, document):
        def walk(shapes):
            for shape in items(shapes):
                yield shape
                if shape.Type == MSO_GROUP:
                    yield from walk(shape.GroupItems)
        yield from walk(document.Shapes)
        # One collection holds the shapes of every header and footer in the document.
        header = document.Sections.Item(1).Headers.Item(WD_HEADER_FOOTER_PRIMARY)
        yield from walk(header.Shapes)

    def _remove_binary_objects(self, document, report):
        removed = 0
        for shape in list(self._all_shapes(document)):
            if shape.Type in BINARY_SHAPE_TYPES:
                shape.Delete()
                removed += 1
        for inline in list(items(document.InlineShapes)):
            if inline.Type in BINARY_INLINE_TYPES:
                inline.Delete()
                removed += 1
        if removed:
            report.actions.append(f"Removed {removed} picture(s), chart(s) or embedded object(s).")

    def _mask_shape(self, shape, report):
        self._mask_attribute(shape, "AlternativeText", report)
        self._mask_attribute(shape, "Title", report)
        if shape.Type in BINARY_SHAPE_TYPES:
            return
        try:
            frame = shape.TextFrame
            has_text = frame.HasText
        except Exception:
            return  # Shapes without a text frame.
        if has_text:
            self._unlink_pii_fields(frame.TextRange, report)
            self._replace_in_range(frame.TextRange, report)

    def _mask_attribute(self, obj, attribute, report):
        value = _safe_text(obj, attribute)
        masked, counts = self.rules.mask_text(value)
        if counts:
            setattr(obj, attribute, masked)
            report.masked(counts)

    def _mask_properties(self, document, report):
        for name in BUILTIN_TEXT_PROPERTIES:
            try:
                prop = document.BuiltInDocumentProperties.Item(name)
                value = prop.Value
            except Exception:
                continue
            if isinstance(value, str):
                masked, counts = self.rules.mask_text(value)
                if counts:
                    prop.Value = masked
                    report.masked(counts)
        for prop in items(document.CustomDocumentProperties):
            if prop.Name.startswith(LABEL_PROPERTY_PREFIX) or prop.Type != MSO_PROPERTY_TYPE_STRING:
                continue
            masked, counts = self.rules.mask_text(prop.Value)
            if counts:
                prop.Value = masked
                report.masked(counts)
        for variable in items(document.Variables):
            masked, counts = self.rules.mask_text(_safe_text(variable, "Value"))
            if counts:
                variable.Value = masked
                report.masked(counts)

    # ------------------------------------------------------------------ validate
    def validate(self, document):
        """Read-only rescan of the saved document. Returns (problems, warnings)."""
        report = Report()
        problems = report.problems
        rules = self.rules
        if document.ProtectionType != WD_NO_PROTECTION:
            problems.append("the document has editing restrictions")
        if document.Revisions.Count:
            problems.append("tracked changes are still present")
        if document.Comments.Count and rules.policy("comments") == "remove":
            problems.append("comments are still present")
        self._show_hidden_text(document, report)
        for position, story in enumerate(self._stories(document), 1):
            problems += [f"story {position} (type {story.StoryType}): {f.kind}"
                         for f in rules.find(self._story_text(story))]
            for field in items(story.Fields):
                problems += [f"story {position} field code: {f.kind}" for f in rules.find(_range_text(field, "Code"))]
        for link in items(document.Hyperlinks):
            for attribute in ("Address", "SubAddress", "ScreenTip", "TextToDisplay"):
                problems += [f"hyperlink {attribute}: {f.kind}" for f in rules.find(_safe_text(link, attribute))]
        embedded_allowed = rules.policy("embedded_content") == "allow"
        for shape in self._all_shapes(document):
            if shape.Type in BINARY_SHAPE_TYPES and not embedded_allowed:
                problems.append(f"{BINARY_SHAPE_TYPES[shape.Type]} is still present")
            for attribute in ("AlternativeText", "Title"):
                problems += [f"shape {attribute}: {f.kind}" for f in rules.find(_safe_text(shape, attribute))]
            if shape.Type not in BINARY_SHAPE_TYPES:
                try:
                    text = shape.TextFrame.TextRange.Text if shape.TextFrame.HasText else ""
                except Exception:
                    text = ""
                problems += [f"shape text: {f.kind}" for f in rules.find(text)]
        for inline in items(document.InlineShapes):
            if inline.Type in BINARY_INLINE_TYPES and not embedded_allowed:
                problems.append(f"{BINARY_INLINE_TYPES[inline.Type]} is still present")
            for attribute in ("AlternativeText", "Title"):
                problems += [f"inline shape {attribute}: {f.kind}" for f in rules.find(_safe_text(inline, attribute))]
        for name in BUILTIN_TEXT_PROPERTIES:
            try:
                value = document.BuiltInDocumentProperties.Item(name).Value
            except Exception:
                continue
            problems += [f"property {name}: {f.kind}" for f in rules.find(value)]
        for prop in items(document.CustomDocumentProperties):
            if not prop.Name.startswith(LABEL_PROPERTY_PREFIX) and prop.Type == MSO_PROPERTY_TYPE_STRING:
                problems += [f"custom property: {f.kind}" for f in rules.find(prop.Value)]
        for variable in items(document.Variables):
            problems += [f"document variable: {f.kind}" for f in rules.find(_safe_text(variable, "Value"))]
        for part in _optional(report, "custom XML parts", lambda: list(items(document.CustomXMLParts))) or []:
            problems += [f"custom XML part: {f.kind}" for f in rules.find(part.XML)]
        if not embedded_allowed and _optional(report, "macros", lambda: document.HasVBProject):
            problems.append("the document contains macros")
        return problems, report.warnings


def _safe_text(obj, attribute):
    try:
        value = getattr(obj, attribute)
    except Exception:
        return ""
    return value if isinstance(value, str) else ""


def _range_text(field, attribute):
    try:
        return getattr(field, attribute).Text or ""
    except Exception:
        return ""
