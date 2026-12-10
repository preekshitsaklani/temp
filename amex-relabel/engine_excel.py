"""Mask PII in a workbook through Excel's object model (COM). Runs inside the Excel STA thread.

The workbook is the encrypted staging copy, opened by desktop Excel under the
user's own identity. Excel decrypts it in memory with the user's usage rights; this
code never touches the encrypted bytes. Nothing unmasked is written anywhere except
that Restricted (still encrypted) staging copy.

Covered:
  * cell values and formulas, on every worksheet, hidden ones included
  * columns whose header names PII (sheet header row and Excel tables)
  * notes (removed by default, or masked), threaded comments (removed)
  * hyperlinks, text boxes and shapes (text and alt text), chart titles
  * page headers and footers, defined names, sheet names
  * document properties (label metadata is never touched), "remove personal information on save"
Blocked by policy (fail-closed), because Excel can't mask them in place:
  pivot caches, Power Pivot data model, data connections and queries, external links,
  pictures and embedded objects, and protected sheets.
Areas the object model doesn't reach are checked afterwards in package_scan.py.

Logs and findings name a sheet by its position and a cell by its address. Cell contents
are never logged.
"""

from __future__ import annotations

import logging

from pii_rules import column_letter, merge_counts

log = logging.getLogger("relabel.excel")

# MsoShapeType values (Office shared enumeration).
MSO_CHART = 3
MSO_GROUP = 6
MSO_SMARTART = 24
BINARY_SHAPE_TYPES = {
    7: "embedded OLE object", 10: "linked OLE object", 11: "linked picture", 12: "ActiveX control",
    13: "picture", 16: "media", 22: "ink", 23: "ink comment", 26: "web video", 27: "Office add-in",
    28: "graphic (SVG)", 29: "linked graphic", 30: "3D model", 31: "linked 3D model",
}
MSO_PROPERTY_TYPE_STRING = 4
XL_MISSING_ITEMS_NONE = 0
XL_LINK_TYPE_EXCEL_LINKS = 1
LABEL_PROPERTY_PREFIX = "MSIP_Label_"
BUILTIN_TEXT_PROPERTIES = ("Title", "Subject", "Author", "Keywords", "Comments", "Last Author",
                           "Category", "Manager", "Company", "Hyperlink base")
HEADER_FOOTER_PARTS = ("LeftHeader", "CenterHeader", "RightHeader", "LeftFooter", "CenterFooter", "RightFooter")
MAX_TEXT_REPLACEMENTS = 1000


class Blocked(Exception):
    """The workbook contains content this tool must not publish automatically."""


def items(collection):
    """Members of a 1-based COM collection, last first (safe while deleting)."""
    for index in range(collection.Count, 0, -1):
        yield collection.Item(index)


def number_text(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def as_grid(value):
    if isinstance(value, tuple):
        return [list(row) if isinstance(row, tuple) else [row] for row in value]
    return [[value]]


class Report:
    def __init__(self):
        self.counts = {}
        self.actions = []
        self.warnings = []
        self.problems = []

    def masked(self, counts):
        merge_counts(self.counts, counts)

    def to_dict(self):
        return {"masked": dict(sorted(self.counts.items())), "actions": self.actions,
                "warnings": self.warnings, "problems": self.problems}


def _optional(report, what, function):
    """For features some Excel versions lack: a failure is a warning, not a stop."""
    try:
        return function()
    except Exception as error:
        report.warnings.append(f"Could not check {what} ({type(error).__name__}); the package scan covers it.")
        log.debug("Optional Excel feature %s unavailable: %r", what, error)
        return None


class ExcelEngine:
    name = "Excel"

    def __init__(self, rules, header_row=True):
        self.rules = rules
        self.header_row = header_row

    # ------------------------------------------------------------------ preflight
    def preflight(self, workbook):
        """Stop before any change if the workbook holds content the policy doesn't allow."""
        report = Report()
        problems = []
        for position, sheet in enumerate(self._worksheets(workbook), 1):
            if sheet.ProtectContents:
                problems.append(f"Sheet {position} is protected. Ask its owner to remove sheet protection in "
                                "Excel; this tool doesn't remove protection.")
        problems += self._policy_problems(workbook, report)
        if problems:
            raise Blocked(" ".join(problems))
        return report

    def _policy_problems(self, workbook, report):
        problems = []
        rules = self.rules
        caches = _optional(report, "pivot caches", lambda: workbook.PivotCaches().Count) or 0
        if caches and rules.policy("pivot_caches") == "fail":
            problems.append(f"The workbook has {caches} pivot cache(s), which keep a copy of the source data. "
                            "Set policies.pivot_caches to 'refresh' to rebuild them from the masked cells.")
        model_tables = _optional(report, "the data model", lambda: workbook.Model.ModelTables.Count) or 0
        if model_tables and rules.policy("data_model") != "allow":
            problems.append(f"The workbook has a Power Pivot data model ({model_tables} table(s)) that Excel's "
                            "object model can't mask. Remove the data model from a copy, or mask its source.")
        connections = _optional(report, "data connections", lambda: workbook.Connections.Count) or 0
        queries = _optional(report, "queries", lambda: workbook.Queries.Count) or 0
        links = _optional(report, "external links", lambda: workbook.LinkSources(XL_LINK_TYPE_EXCEL_LINKS)) or ()
        if connections or queries or links:
            message = (f"The workbook has {connections} connection(s), {queries} query(ies) and {len(links)} "
                       "external link(s). A refresh of the published copy could bring unmasked data back.")
            if rules.policy("external_connections") == "fail":
                problems.append(message + " Set policies.external_connections to 'warn' to continue.")
            else:
                report.warnings.append(message)
        embedded_policy = rules.policy("embedded_content")
        if embedded_policy == "fail":
            found = self._binary_shapes(workbook)
            if found:
                problems.append(f"The workbook contains {len(found)} picture(s) or embedded object(s) "
                                f"({', '.join(sorted(set(found)))}) that can't be checked for PII. Set "
                                "policies.embedded_content to 'remove' or review them and set 'allow'.")
        return problems

    def _binary_shapes(self, workbook):
        found = []
        for sheet in self._worksheets(workbook):
            for shape in self._shapes(sheet.Shapes):
                kind = BINARY_SHAPE_TYPES.get(shape.Type)
                if kind:
                    found.append(kind)
        return found

    # ------------------------------------------------------------------ mask
    def mask(self, app, workbook):
        report = Report()
        rules = self.rules
        sheets = list(self._worksheets(workbook))
        for position, sheet in enumerate(sheets, 1):
            self._mask_cells(sheet, position, report)
        _optional(report, "recalculation", app.Calculate)
        for position, sheet in enumerate(sheets, 1):
            # Formulas whose result still contains PII (e.g. joining other cells) become masked text.
            self._mask_cells(sheet, position, report, formulas_only=True)
        for position, sheet in enumerate(sheets, 1):
            self._mask_comments(sheet, position, report)
            self._mask_hyperlinks(sheet, position, report)
            self._mask_shapes(sheet, position, report)
            self._mask_headers_footers(sheet, position, report)
            self._mask_sheet_name(sheet, position, report)
        for chart_sheet in items(workbook.Charts):
            self._mask_chart(chart_sheet, report)
        self._mask_names(workbook, report)
        self._mask_properties(workbook, report)
        if rules.policy("pivot_caches") == "refresh":
            self._refresh_pivots(sheets, report)
        if rules.policy("remove_personal_information"):
            workbook.RemovePersonalInformation = True
            report.actions.append("Set 'remove personal information from file properties on save'.")
        return report

    def _worksheets(self, workbook):
        return [workbook.Worksheets.Item(index) for index in range(1, workbook.Worksheets.Count + 1)]

    def _header_columns(self, sheet, top, left, grid):
        """Map absolute column -> (kind, first data row) from the header row and Excel tables."""
        columns = {}
        if self.header_row and grid:
            for offset, header in enumerate(grid[0]):
                kind = self.rules.header_kind(header)
                if kind:
                    columns[left + offset] = (kind, top + 1)
        for table in items(sheet.ListObjects):
            header_range = table.HeaderRowRange
            if header_range is None:
                continue
            row = header_range.Row
            for offset, header in enumerate(as_grid(header_range.Value2)[0]):
                kind = self.rules.header_kind(header)
                if kind:
                    columns[header_range.Column + offset] = (kind, row + 1)
        return columns

    def _mask_cells(self, sheet, position, report, formulas_only=False):
        used = sheet.UsedRange
        top, left = used.Row, used.Column
        values = as_grid(used.Value2)
        formulas = as_grid(used.Formula)
        header_columns = {} if formulas_only else self._header_columns(sheet, top, left, values)
        changed = 0
        for r, row in enumerate(values):
            for c, value in enumerate(row):
                absolute_row, absolute_col = top + r, left + c
                formula = formulas[r][c]
                is_formula = isinstance(formula, str) and formula.startswith("=")
                if formulas_only and not is_formula:
                    continue
                new_value, counts = self._masked_cell(value, formula if is_formula else None,
                                                      header_columns.get(absolute_col), absolute_row,
                                                      check_result=formulas_only)
                if counts:
                    sheet.Cells(absolute_row, absolute_col).Value2 = new_value
                    report.masked(counts)
                    changed += 1
        if changed:
            report.actions.append(f"Sheet {position}: masked {changed} cell(s).")

    def _masked_cell(self, value, formula, header, row, check_result=False):
        """Return (new_value, counts); counts is empty when the cell is left as it is.

        Formula results are only judged after recalculation (check_result=True): a formula
        that just references a cell masked in the first pass stays a formula.
        """
        rules = self.rules
        if header and row >= header[1] and value not in (None, "") and not rules.is_masked_value(value):
            return rules.replacement(header[0], number_text(value)), {header[0]: 1}
        if formula is not None:
            literal_counts = rules.mask_text(formula)[1]
            result_text, result_counts = value, {}
            if literal_counts or check_result:
                if isinstance(value, str):
                    result_text, result_counts = rules.mask_text(value)
                elif rules.number_kind(value):
                    result_text, result_counts = rules.replacement("CARD", number_text(value)), {"CARD": 1}
            if literal_counts or result_counts:
                # Replace the formula by its (masked) result, so no PII stays in the formula text.
                return result_text, merge_counts(dict(literal_counts), result_counts)
            return value, {}
        if isinstance(value, str):
            masked, counts = rules.mask_text(value)
            return masked, counts
        kind = rules.number_kind(value)
        if kind:
            return rules.replacement(kind, number_text(value)), {kind: 1}
        return value, {}

    def _mask_comments(self, sheet, position, report):
        threaded = _optional(report, "threaded comments", lambda: list(items(sheet.CommentsThreaded))) or []
        for comment in threaded:
            comment.Delete()
        if threaded:
            report.actions.append(f"Sheet {position}: removed {len(threaded)} threaded comment(s).")
        notes = list(items(sheet.Comments))
        if not notes:
            return
        if self.rules.policy("comments") == "remove":
            for note in notes:
                note.Delete()
            report.actions.append(f"Sheet {position}: removed {len(notes)} note(s).")
            return
        for note in notes:
            masked, counts = self.rules.mask_text(note.Text())
            if counts:
                note.Text(masked)
                report.masked(counts)

    def _mask_hyperlinks(self, sheet, position, report):
        removed = 0
        for link in items(sheet.Hyperlinks):
            texts = [link.Address, link.SubAddress, link.ScreenTip, link.TextToDisplay]
            counts = {}
            for text in texts:
                merge_counts(counts, self.rules.mask_text(text if isinstance(text, str) else "")[1])
            if counts:
                link.Delete()  # Removes the link; the cell text is masked with the cells.
                report.masked(counts)
                removed += 1
        if removed:
            report.actions.append(f"Sheet {position}: removed {removed} hyperlink(s) that contained PII.")

    def _shapes(self, shapes):
        for shape in items(shapes):
            yield shape
            if shape.Type == MSO_GROUP:
                yield from self._shapes(shape.GroupItems)

    def _mask_shapes(self, sheet, position, report):
        policy = self.rules.policy("embedded_content")
        removed = 0
        for shape in list(self._shapes(sheet.Shapes)):
            if shape.Type in BINARY_SHAPE_TYPES:
                if policy == "remove":
                    shape.Delete()
                    removed += 1
                    continue
            self._mask_attribute(shape, "AlternativeText", report)
            self._mask_attribute(shape, "Title", report)
            if shape.Type == MSO_CHART:
                self._mask_chart(shape.Chart, report)
            elif shape.Type == MSO_SMARTART:
                for node in items(shape.SmartArt.AllNodes):
                    self._mask_text_range(node.TextFrame2.TextRange, report)
            else:
                text_frame = _optional(report, "shape text", lambda: shape.TextFrame2)
                if text_frame is not None and text_frame.HasText:
                    self._mask_text_range(text_frame.TextRange, report)
        if removed:
            report.actions.append(f"Sheet {position}: removed {removed} picture(s) or embedded object(s).")

    def _mask_text_range(self, text_range, report):
        """Replace PII inside a TextRange2, keeping the formatting of the rest of the text."""
        mapping, counts = self.rules.replacement_map(text_range.Text)
        if not mapping:
            return
        for original, (_, replacement) in mapping.items():
            for _ in range(MAX_TEXT_REPLACEMENTS):
                if text_range.Replace(original, replacement) is None:
                    break
        if self.rules.find(text_range.Text):
            text_range.Text = self.rules.mask_text(text_range.Text)[0]
        report.masked(counts)

    def _mask_attribute(self, obj, attribute, report):
        try:
            value = getattr(obj, attribute)
        except Exception:
            return
        if isinstance(value, str):
            masked, counts = self.rules.mask_text(value)
            if counts:
                setattr(obj, attribute, masked)
                report.masked(counts)

    def _mask_chart(self, chart, report):
        if chart.HasTitle:
            self._mask_attribute(chart.ChartTitle, "Text", report)

    def _mask_headers_footers(self, sheet, position, report):
        setup = _optional(report, f"page setup of sheet {position}", lambda: sheet.PageSetup)
        if setup is None:
            return
        for part in HEADER_FOOTER_PARTS:
            self._mask_attribute(setup, part, report)
        for page in ("FirstPage", "EvenPage"):
            page_object = _optional(report, "first/even page headers", lambda: getattr(setup, page))
            if page_object is None:
                continue
            for part in HEADER_FOOTER_PARTS:
                self._mask_attribute(getattr(page_object, part), "Text", report)

    def _mask_sheet_name(self, sheet, position, report):
        counts = self.rules.mask_text(sheet.Name)[1]
        if counts:
            sheet.Name = f"Sheet{position}"
            report.masked(counts)
            report.actions.append(f"Sheet {position}: renamed (its name contained PII).")

    def _mask_names(self, workbook, report):
        changed = 0
        for name in items(workbook.Names):
            masked, counts = self.rules.mask_text(name.RefersTo)
            comment_counts = self.rules.mask_text(_safe_text(name, "Comment"))[1]
            if counts or comment_counts:
                try:
                    if counts:
                        name.RefersTo = masked
                    if comment_counts:
                        name.Comment = ""
                except Exception:
                    name.Delete()
                report.masked(merge_counts(counts, comment_counts))
                changed += 1
        if changed:
            report.actions.append(f"Masked {changed} defined name(s).")

    def _mask_properties(self, workbook, report):
        builtin = workbook.BuiltinDocumentProperties
        for name in BUILTIN_TEXT_PROPERTIES:
            try:
                prop = builtin.Item(name)
                value = prop.Value
            except Exception:
                continue  # Not set in this file.
            if isinstance(value, str):
                masked, counts = self.rules.mask_text(value)
                if counts:
                    prop.Value = masked
                    report.masked(counts)
        for prop in items(workbook.CustomDocumentProperties):
            if prop.Name.startswith(LABEL_PROPERTY_PREFIX):
                continue  # Sensitivity label metadata is managed by Office only.
            if prop.Type == MSO_PROPERTY_TYPE_STRING:
                masked, counts = self.rules.mask_text(prop.Value)
                if counts:
                    prop.Value = masked
                    report.masked(counts)

    def _refresh_pivots(self, sheets, report):
        refreshed = 0
        for sheet in sheets:
            for table in items(sheet.PivotTables()):
                cache = table.PivotCache()
                cache.MissingItemsLimit = XL_MISSING_ITEMS_NONE  # Drop old (unmasked) items from the cache.
                cache.Refresh()
                refreshed += 1
        report.actions.append(f"Refreshed {refreshed} pivot table(s) from the masked cells.")

    # ------------------------------------------------------------------ validate
    def validate(self, workbook):
        """Read-only rescan of the saved workbook. Returns a list of problems (empty = clean)."""
        report = Report()
        problems = report.problems
        rules = self.rules
        for position, sheet in enumerate(self._worksheets(workbook), 1):
            used = sheet.UsedRange
            top, left = used.Row, used.Column
            values = as_grid(used.Value2)
            formulas = as_grid(used.Formula)
            headers = self._header_columns(sheet, top, left, values)
            for r, row in enumerate(values):
                for c, value in enumerate(row):
                    where = f"sheet {position} {column_letter(left + c)}{top + r}"
                    header = headers.get(left + c)
                    if header and top + r >= header[1] and not rules.is_masked_value(value):
                        problems.append(f"{where}: {header[0]} column value is not masked")
                    kinds = {f.kind for text in (value, formulas[r][c]) for f in rules.find(text)}
                    if rules.number_kind(value):
                        kinds.add("CARD")
                    problems += [f"{where}: {kind}" for kind in sorted(kinds)]
            if sheet.Comments.Count and rules.policy("comments") == "remove":
                problems.append(f"sheet {position}: notes are still present")
            for note in items(sheet.Comments):
                problems += [f"sheet {position} note: {f.kind}" for f in rules.find(note.Text())]
            threaded = _optional(report, "threaded comments", lambda: sheet.CommentsThreaded.Count) or 0
            if threaded:
                problems.append(f"sheet {position}: threaded comments are still present")
            for link in items(sheet.Hyperlinks):
                for text in (link.Address, link.SubAddress, link.ScreenTip, link.TextToDisplay):
                    problems += [f"sheet {position} hyperlink: {f.kind}" for f in rules.find(text)]
            for shape in self._shapes(sheet.Shapes):
                problems += self._shape_problems(shape, position)
            setup = _optional(report, "page setup", lambda: sheet.PageSetup)
            if setup is not None:
                for part in HEADER_FOOTER_PARTS:
                    problems += [f"sheet {position} {part}: {f.kind}" for f in rules.find(getattr(setup, part))]
            problems += [f"sheet {position} name: {f.kind}" for f in rules.find(sheet.Name)]
            if sheet.ProtectContents:
                problems.append(f"sheet {position} is protected")
        for name in items(workbook.Names):
            problems += [f"defined name: {f.kind}" for f in rules.find(name.RefersTo)]
        for name in BUILTIN_TEXT_PROPERTIES:
            try:
                value = workbook.BuiltinDocumentProperties.Item(name).Value
            except Exception:
                continue
            problems += [f"property {name}: {f.kind}" for f in rules.find(value)]
        for prop in items(workbook.CustomDocumentProperties):
            if not prop.Name.startswith(LABEL_PROPERTY_PREFIX) and prop.Type == MSO_PROPERTY_TYPE_STRING:
                problems += [f"custom property: {f.kind}" for f in rules.find(prop.Value)]
        for part in _optional(report, "custom XML parts", lambda: list(items(workbook.CustomXMLParts))) or []:
            problems += [f"custom XML part: {f.kind}" for f in rules.find(part.XML)]
        if rules.policy("pivot_caches") != "refresh":
            problems += self._policy_problems(workbook, report)
        else:
            problems += [p for p in self._policy_problems(workbook, report) if "pivot" not in p]
        return problems, report.warnings

    def _shape_problems(self, shape, position):
        rules = self.rules
        problems = []
        if shape.Type in BINARY_SHAPE_TYPES and rules.policy("embedded_content") != "allow":
            problems.append(f"sheet {position}: {BINARY_SHAPE_TYPES[shape.Type]} is still present")
        for attribute in ("AlternativeText", "Title"):
            problems += [f"sheet {position} shape {attribute}: {f.kind}"
                         for f in rules.find(_safe_text(shape, attribute))]
        if shape.Type == MSO_CHART:
            chart = shape.Chart
            if chart.HasTitle:
                problems += [f"sheet {position} chart title: {f.kind}" for f in rules.find(chart.ChartTitle.Text)]
        elif shape.Type not in BINARY_SHAPE_TYPES and shape.Type != MSO_SMARTART:
            try:
                frame = shape.TextFrame2
                text = frame.TextRange.Text if frame.HasText else ""
            except Exception:
                text = ""
            problems += [f"sheet {position} shape text: {f.kind}" for f in rules.find(text)]
        return problems


def _safe_text(obj, attribute):
    try:
        value = getattr(obj, attribute)
    except Exception:
        return ""
    return value if isinstance(value, str) else ""
