"""Fake Excel and Word object models for the masking tests (no Windows or Office needed).

They mirror the members the engines use. Saving writes a real file: an OLE-like
encrypted stand-in while the Restricted label is applied, or a minimal Office Open XML
package with every text the fake holds once it's Public. The independent package scan
therefore checks what the fake actually "saved".
"""

from __future__ import annotations

from html import escape
from types import SimpleNamespace
import zipfile

import detect

RESTRICTED_BYTES = detect.OLE_MAGIC + b"\x00" * 24 + "DRMEncryptedDataSpace".encode("utf-16-le")


class Coll:
    """1-based COM collection."""

    def __init__(self, items=()):
        self.items = []
        for item in items:
            self.add(item)

    def add(self, item):
        try:
            item._owner = self
        except AttributeError:
            pass
        self.items.append(item)
        return item

    @property
    def Count(self):
        return len(self.items)

    def Item(self, index):
        return self.items[index - 1]

    __call__ = Item

    def __iter__(self):
        return iter(list(self.items))


class Deletable:
    _owner = None

    def Delete(self):
        self._owner.items.remove(self)


class Props:
    """BuiltinDocumentProperties: Item(name) fails for properties that are not set, like Office."""

    def __init__(self, **values):
        self.values = {name.replace("_", " "): SimpleNamespace(Value=value) for name, value in values.items()}

    def Item(self, name):
        if name not in self.values:
            raise KeyError(name)
        return self.values[name]


class Prop(Deletable):
    def __init__(self, name, value, type_=4):
        self.Name, self.Value, self.Type = name, value, type_


class LabelInfo:
    def __init__(self, label=None):
        self.LabelId = label.label_id if label else ""
        self.SiteId = label.site_id if label else ""
        self.LabelName = label.name if label else ""
        self.AssignmentMethod = -1
        self.IsEnabled = bool(label)
        self.Justification = ""


class SensitivityLabel:
    def __init__(self, document, registry):
        self.document = document
        self.registry = registry  # label_id -> Label

    def GetLabel(self):
        return LabelInfo(self.document.label)

    def CreateLabelInfo(self):
        return LabelInfo()

    def SetLabel(self, info, context):
        self.document.set_label_calls.append(info.LabelId)
        self.document.label = self.registry[info.LabelId]


class FakeDocumentBase:
    """Label, save and close behavior shared by the fake workbook and document."""

    def __init__(self, path, label, registry, restricted):
        self.path = path
        self.label = label
        self.restricted = restricted
        self.SensitivityLabel = SensitivityLabel(self, registry)
        self.set_label_calls = []
        self.ReadOnly = False
        self.Saved = True
        self.save_count = 0

    def Save(self):
        self.save_count += 1
        if self.label is not None and self.label.label_id == self.restricted.label_id:
            data = RESTRICTED_BYTES
            with open(self.path, "wb") as handle:
                handle.write(data)
        else:
            self.write_package(self.path)
        self.Saved = True

    def write_package(self, path):
        body = "".join(f"<si><t>{escape(text)}</t></si>" for text in self.all_text() if text)
        with zipfile.ZipFile(path, "w") as package:
            package.writestr("[Content_Types].xml", f'<Types><Default ContentType="{self.content_type}"/></Types>')
            package.writestr(self.text_part, f"<sst>{body}</sst>")


class FakeOfficeApp:
    def __init__(self, documents, kind):
        self.store = documents  # path -> fake document (state survives close/reopen, like a saved file)
        self.open_list = Coll()
        self.calculations = 0
        if kind == "excel":
            self.Workbooks = self
        else:
            self.Documents = self

    @property
    def Count(self):
        return self.open_list.Count

    def Item(self, index):
        return self.open_list.Item(index)

    def Open(self, path, *args):
        document = self.store[path]
        document.ReadOnly = bool(args[1])
        document.app = self
        self.open_list.add(document)
        return document

    def Calculate(self):
        self.calculations += 1
        for document in self.open_list:
            document.calculate()


def fake_runner(app):
    backend = SimpleNamespace(missing=None, pump=lambda: None)

    def run_office(task, office_app, timeout):
        return task(app, backend)
    return run_office


# ----------------------------------------------------------------------------- Excel
class Cell:
    def __init__(self, sheet, row, col):
        self.sheet, self.row, self.col = sheet, row, col

    @property
    def Value2(self):
        return self.sheet.values.get((self.row, self.col))

    @Value2.setter
    def Value2(self, value):
        if (self.row, self.col) in self.sheet.ignore_writes:
            return  # Simulates a write Excel didn't apply.
        self.sheet.values[(self.row, self.col)] = value
        self.sheet.formulas.pop((self.row, self.col), None)


class Grid:
    """A worksheet range read in one call, like Range.Value2 / Range.Formula."""

    def __init__(self, sheet, top, left, bottom, right):
        self.sheet, self.Row, self.Column = sheet, top, left
        self.bottom, self.right = bottom, right

    def _grid(self, cell):
        rows = tuple(tuple(cell(r, c) for c in range(self.Column, self.right + 1))
                     for r in range(self.Row, self.bottom + 1))
        if len(rows) == 1 and len(rows[0]) == 1:
            return rows[0][0]
        return rows

    @property
    def Value2(self):
        return self._grid(lambda r, c: self.sheet.values.get((r, c)))

    @property
    def Formula(self):
        def formula(r, c):
            if (r, c) in self.sheet.formulas:
                return self.sheet.formulas[(r, c)][0]
            value = self.sheet.values.get((r, c))
            return "" if value is None else str(value)
        return self._grid(formula)


class TextRange2:
    def __init__(self, text):
        self.Text = text

    def Replace(self, find, replace):
        if find not in self.Text:
            return None
        self.Text = self.Text.replace(find, replace, 1)
        return self


class Shape(Deletable):
    def __init__(self, type_, text=None, alt="", title="", chart_title=None, group=()):
        self.Type = type_
        self.AlternativeText = alt
        self.Title = title
        self.TextFrame2 = SimpleNamespace(HasText=text is not None, TextRange=TextRange2(text or ""))
        self.GroupItems = Coll(group)
        self.Chart = SimpleNamespace(HasTitle=chart_title is not None,
                                     ChartTitle=SimpleNamespace(Text=chart_title or ""))


class Note(Deletable):
    def __init__(self, text):
        self.text = text

    def Text(self, value=None):
        if value is not None:
            self.text = value
        return self.text


class Link(Deletable):
    def __init__(self, address="", sub="", tip="", display=""):
        self.Address, self.SubAddress, self.ScreenTip, self.TextToDisplay = address, sub, tip, display


class Sheet:
    def __init__(self, name, rows=None, formulas=None, top=1, left=1):
        self.Name = name
        self.ProtectContents = False
        self.values = {}
        self.formulas = {}  # (r, c) -> (formula text, function(sheet) -> value)
        self.ignore_writes = set()
        for r, row in enumerate(rows or [], top):
            for c, value in enumerate(row, left):
                if value is not None:
                    self.values[(r, c)] = value
        for key, (text, function) in (formulas or {}).items():
            self.formulas[key] = (text, function)
            self.values[key] = function(self)
        self.Comments = Coll()
        self.CommentsThreaded = Coll()
        self.Hyperlinks = Coll()
        self.Shapes = Coll()
        self.ListObjects = Coll()
        self.pivot_tables = Coll()
        self.PageSetup = SimpleNamespace(LeftHeader="", CenterHeader="", RightHeader="",
                                         LeftFooter="", CenterFooter="", RightFooter="")

    def PivotTables(self):
        return self.pivot_tables

    def Cells(self, row, col):
        return Cell(self, row, col)

    @property
    def UsedRange(self):
        keys = set(self.values) | set(self.formulas)
        if not keys:
            return Grid(self, 1, 1, 1, 1)
        rows = [r for r, _ in keys]
        cols = [c for _, c in keys]
        return Grid(self, min(rows), min(cols), max(rows), max(cols))

    def calculate(self):
        for key, (_, function) in self.formulas.items():
            self.values[key] = function(self)

    def all_text(self):
        texts = [str(v) for v in self.values.values()] + [f[0] for f in self.formulas.values()]
        texts += [n.text for n in self.Comments] + [self.Name]
        texts += [t for link in self.Hyperlinks for t in (link.Address, link.SubAddress, link.ScreenTip)]
        texts += [s.TextFrame2.TextRange.Text for s in self.Shapes] + [s.AlternativeText for s in self.Shapes]
        texts += list(vars(self.PageSetup).values())
        return texts


class Name(Deletable):
    def __init__(self, refers_to, comment=""):
        self.RefersTo, self.Comment = refers_to, comment


class Workbook(FakeDocumentBase):
    content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
    text_part = "xl/sharedStrings.xml"

    def __init__(self, path, sheets, label, registry, restricted):
        super().__init__(path, label, registry, restricted)
        self.Worksheets = Coll(sheets)
        self.Charts = Coll()
        self.Names = Coll()
        self.BuiltinDocumentProperties = Props(Title="Customer list", Author="Synthetic Generator")
        self.CustomDocumentProperties = Coll()
        self.pivot_caches = Coll()
        self.Model = SimpleNamespace(ModelTables=Coll())
        self.Connections = Coll()
        self.Queries = Coll()
        self.links = None
        self.CustomXMLParts = Coll()
        self.RemovePersonalInformation = False

    def PivotCaches(self):
        return self.pivot_caches

    def LinkSources(self, kind):
        return self.links

    def Close(self, save_changes):
        self.app.open_list.items.remove(self)

    def calculate(self):
        for sheet in self.Worksheets:
            sheet.calculate()

    def all_text(self):
        texts = [t for sheet in self.Worksheets for t in sheet.all_text()]
        texts += [n.RefersTo for n in self.Names]
        texts += [p.Value for p in self.BuiltinDocumentProperties.values.values() if isinstance(p.Value, str)]
        texts += [p.Value for p in self.CustomDocumentProperties if isinstance(p.Value, str)]
        return texts


# ----------------------------------------------------------------------------- Word
class Holder:
    def __init__(self, text):
        self.text = text


class Find:
    def __init__(self, text_range):
        self.range = text_range
        self.Replacement = SimpleNamespace(ClearFormatting=lambda: None)
        self.executions = []

    def ClearFormatting(self):
        pass

    def Execute(self, find_text, match_case, whole_word, wildcards, sounds_like, all_forms, forward, wrap,
                format_, replace_with, replace):
        assert replace == 2 and wrap == 0 and not wildcards
        find_text = find_text.replace("^^", "^")
        replace_with = replace_with.replace("^^", "^")
        found = find_text in self.range.holder.text
        self.range.holder.text = self.range.holder.text.replace(find_text, replace_with)
        return found


class Field(Deletable):
    def __init__(self, code, result):
        self.Code = SimpleNamespace(Text=code)
        self.Result = SimpleNamespace(Text=result)
        self.unlinked = False

    def Unlink(self):
        self.unlinked = True
        self._owner.items.remove(self)


class WordRange:
    def __init__(self, text, story_type=1, fields=(), next_story=None, hidden=""):
        self.holder = Holder(text)
        self.hidden = Holder(hidden)  # Text formatted as hidden: only visible with IncludeHiddenText.
        self.StoryType = story_type
        self.Fields = Coll(fields)
        self.NextStoryRange = next_story
        self.TextRetrievalMode = SimpleNamespace(IncludeHiddenText=False, IncludeFieldCodes=False)

    @property
    def Text(self):
        text = self.holder.text
        if self.TextRetrievalMode.IncludeHiddenText and self.hidden.text:
            text += self.hidden.text
        return text

    @property
    def Duplicate(self):
        return _RangeView(self)

    @property
    def Find(self):
        return Find(self)


class _RangeView:
    """Range.Duplicate: same story; Find/Replace also reaches hidden text, which Word searches when shown."""

    def __init__(self, story):
        self.story = story

    @property
    def Find(self):
        story = self.story
        main = Find(story)
        hidden = Find(SimpleNamespace(holder=story.hidden))

        class Combined:
            Replacement = main.Replacement

            def ClearFormatting(self):
                pass

            def Execute(self, *args):
                return main.Execute(*args) | hidden.Execute(*args)
        return Combined()


class WordShape(Deletable):
    def __init__(self, type_, text=None, alt="", group=()):
        self.Type = type_
        self.AlternativeText = alt
        self.Title = ""
        self.TextFrame = SimpleNamespace(HasText=text is not None, TextRange=WordRange(text or "", 5))
        self.GroupItems = Coll(group)


class Revisions:
    def __init__(self, count=0):
        self.Count = count
        self.accepted = False

    def AcceptAll(self):
        self.accepted = True
        self.Count = 0


class WordDocument(FakeDocumentBase):
    content_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    text_part = "word/document.xml"

    def __init__(self, path, stories, label, registry, restricted):
        super().__init__(path, label, registry, restricted)
        self.stories = list(stories)
        self.ProtectionType = -1
        self.Revisions = Revisions()
        self.TrackRevisions = True
        self.ActiveWindow = SimpleNamespace(View=SimpleNamespace(ShowHiddenText=False))
        self.Comments = Coll()
        self.Hyperlinks = Coll()
        self.Shapes = Coll()
        self.header_shapes = Coll()
        self.Sections = Coll([SimpleNamespace(Headers=Coll([SimpleNamespace(Shapes=self.header_shapes)]))])
        self.InlineShapes = Coll()
        self.BuiltInDocumentProperties = Props(Title="Letter", Author="Synthetic Generator")
        self.CustomDocumentProperties = Coll()
        self.Variables = Coll()
        self.CustomXMLParts = Coll()
        self.HasVBProject = False
        self.RemovePersonalInformation = False
        self.exported = []

    @property
    def StoryRanges(self):
        return iter(self.stories)

    def DeleteAllComments(self):
        self.Comments.items.clear()
        self.stories = [s for s in self.stories if s.StoryType != 4]

    def Close(self, save_changes):
        self.app.open_list.items.remove(self)

    def calculate(self):
        pass

    def ExportAsFixedFormat(self, path, export_format, *args):
        assert export_format == 17
        self.exported.append(path)
        text = " ".join(t for t in self.all_text() if t)
        try:
            import pymupdf
        except ImportError:
            with open(path, "wb") as handle:
                handle.write(b"%PDF-1.7\n1 0 obj\n<< /Type /Catalog >>\nendobj\n%%EOF\n")
            return
        document = pymupdf.open()
        document.new_page().insert_textbox((36, 36, 560, 800), text, fontsize=8)
        document.save(path)
        document.close()

    def all_text(self):
        texts = []
        for story in self.stories:
            while story is not None:
                texts += [story.holder.text, story.hidden.text] + [f.Code.Text for f in story.Fields]
                story = story.NextStoryRange
        texts += [s.TextFrame.TextRange.Text for s in list(self.Shapes) + list(self.header_shapes)]
        texts += [link.Address for link in self.Hyperlinks]
        texts += [p.Value for p in self.BuiltInDocumentProperties.values.values() if isinstance(p.Value, str)]
        texts += [p.Value for p in self.CustomDocumentProperties if isinstance(p.Value, str)]
        texts += [v.Value for v in self.Variables]
        return texts
