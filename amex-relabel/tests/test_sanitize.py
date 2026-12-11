"""Mask -> validate -> classify pipeline for Excel and Word, with fake Office object models."""

import json
from pathlib import Path
import sys
import tempfile
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import detect  # noqa: E402
import fakes_office as fx  # noqa: E402
from pii_rules import PiiRules  # noqa: E402
import relabel  # noqa: E402
import sanitize  # noqa: E402

RESTRICTED = relabel.Label("AMEX Restricted", "aaaaaaaa-aaaa-4aaa-aaaa-aaaaaaaaaaaa",
                           "cccccccc-cccc-4ccc-cccc-cccccccccccc")
PUBLIC = relabel.Label("AMEX Public", "bbbbbbbb-bbbb-4bbb-bbbb-bbbbbbbbbbbb", RESTRICTED.site_id)
INTERNAL = relabel.Label("AMEX Internal", "dddddddd-dddd-4ddd-dddd-dddddddddddd", RESTRICTED.site_id)
UNCONFIGURED = relabel.Label("Other", "eeeeeeee-eeee-4eee-eeee-eeeeeeeeeeee", RESTRICTED.site_id)
REGISTRY = {label.label_id: label for label in (RESTRICTED, PUBLIC, INTERNAL, UNCONFIGURED)}
LABEL_PROPERTY = "MSIP_Label_aaaaaaaa-aaaa-4aaa-aaaa-aaaaaaaaaaaa_Enabled"

# Fictional values only (example.com, 555-01xx, 9xx SSN range, public test card numbers).
EMAIL = "avery.testwell1@example.com"
EMAIL2 = "jordan.mockley2@example.com"
PHONE = "(555) 555-0142"
SSN = "912-34-5678"
CARD = "378282246310005"
ALL_PII = [EMAIL, EMAIL2, PHONE, SSN, CARD, "4111111111111111", "Avery Testwell", "555-0199"]


class PipelineCase(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.staging = self.root / "staging"
        self.out = self.root / "out"
        self.out.mkdir()
        self.store = {}

    def tearDown(self):
        self.tmp.cleanup()

    def source(self, name):
        path = self.root / name
        path.write_bytes(fx.RESTRICTED_BYTES + b"synthetic restricted source")
        return path

    def run_pipeline(self, path, kind, rules=None, **options):
        app = fx.FakeOfficeApp(self.store, kind)
        options.setdefault("output_dir", self.out)
        options.setdefault("staging_dir", self.staging)
        options.setdefault("run_office", fx.fake_runner(app))
        options.setdefault("internal", INTERNAL)
        results = sanitize.process([path], rules or PiiRules(), RESTRICTED, PUBLIC, "Masked per ticket 42",
                                   **options)
        return results[0]

    def staged_document(self):
        """The fake document Office saw (keyed by its staging path)."""
        self.assertEqual(len(self.store), 1)
        return next(iter(self.store.values()))

    def register(self, factory):
        """Create the fake document lazily when the pipeline copies the source into staging."""
        store = self.store

        class Lazy(dict):
            def __missing__(self, path):
                document = factory(path)
                self[path] = document
                return document
        self.store = Lazy(store)
        return self.store

    def assert_no_pii(self, text):
        for value in ALL_PII:
            self.assertNotIn(value, text)

    def assert_staging_empty(self):
        self.assertEqual(list(self.staging.glob("*")) if self.staging.exists() else [], [])


def build_workbook(path):
    customers = fx.Sheet("Customers", [
        ["Customer ID", "Full Name", "Email", "Card Number", "Notes", "Balance"],
        ["CUST-00001", "Avery Testwell", EMAIL, float(CARD), f"Called {PHONE} about SSN {SSN}", 1250.5],
        ["CUST-00002", "Jordan Mockley", EMAIL2, "4111111111111111", "No issues", 99.0],
    ], formulas={
        (2, 7): ('=C2&" (primary)"', lambda s: f"{s.values.get((2, 3))} (primary)"),
        (3, 7): (f'=IF(B3="x","{SSN}","ok")', lambda s: "ok"),
        (3, 8): ("=F2+F3", lambda s: s.values.get((2, 6), 0) + s.values.get((3, 6), 0)),
    })
    customers.Comments.add(fx.Note(f"Escalated by {PHONE}"))
    customers.CommentsThreaded.add(fx.Note("Threaded: please check"))
    customers.Hyperlinks.add(fx.Link(address=f"mailto:{EMAIL}", display="Email the customer"))
    customers.Shapes.add(fx.Shape(17, text=f"Contact {EMAIL2} today", alt=f"Box for {EMAIL2}"))
    customers.Shapes.add(fx.Shape(3, chart_title=f"Calls to {PHONE}"))
    customers.PageSetup.CenterHeader = f"Prepared for {EMAIL}"
    hidden = fx.Sheet("Notes", [[f"Backup contact {EMAIL2}, SSN {SSN}"]])
    workbook = fx.Workbook(path, [customers, hidden], RESTRICTED, REGISTRY, RESTRICTED)
    workbook.Names.add(fx.Name(f'="{EMAIL}"'))
    workbook.BuiltinDocumentProperties.values["Subject"] = fx.SimpleNamespace(Value=f"Owner {EMAIL}")
    workbook.CustomDocumentProperties.add(fx.Prop(LABEL_PROPERTY, "true"))
    workbook.CustomDocumentProperties.add(fx.Prop("Reviewer", f"{EMAIL2}"))
    return workbook


class ExcelPipelineTests(PipelineCase):
    def test_masks_every_area_then_publishes_public(self):
        source = self.source("Customers.xlsx")
        before = source.read_bytes()
        self.register(build_workbook)
        result = self.run_pipeline(source, "excel")

        self.assertEqual(result["status"], "ok", result.get("message"))
        report = result["report"]
        output = Path(report["output"])
        self.assertEqual(output, self.out / "Customers_Public.xlsx")
        self.assertEqual(detect.identify(output).protection, "none")
        self.assertEqual(report["label_before"]["label_id"], RESTRICTED.label_id)
        self.assertEqual(report["label_after"]["label_id"], PUBLIC.label_id)
        self.assertEqual(report["validation"]["package_scan"], "passed")
        self.assertEqual(source.read_bytes(), before)
        self.assert_staging_empty()

        workbook = self.staged_document()
        sheet = workbook.Worksheets.Item(1)
        self.assertEqual(sheet.values[(1, 2)], "Full Name")              # header kept
        self.assertEqual(sheet.values[(2, 1)], "CUST-00001")             # not PII
        self.assertEqual(sheet.values[(2, 2)], "[NAME]")                 # masked by header rule
        self.assertEqual(sheet.values[(2, 3)], "[EMAIL]")
        self.assertEqual(sheet.values[(2, 4)], "[CARD]")                 # numeric card
        self.assertEqual(sheet.values[(2, 5)], "Called [PHONE] about SSN [SSN]")
        self.assertEqual(sheet.values[(2, 6)], 1250.5)                   # balance untouched
        self.assertEqual(sheet.values[(2, 7)], "[EMAIL] (primary)")      # formula recalculated, kept
        self.assertIn((2, 7), sheet.formulas)
        self.assertEqual(sheet.values[(3, 7)], "ok")                     # formula with SSN literal -> value
        self.assertNotIn((3, 7), sheet.formulas)
        self.assertIn((3, 8), sheet.formulas)                            # unrelated formula kept
        self.assertEqual(sheet.Comments.Count, 0)
        self.assertEqual(sheet.CommentsThreaded.Count, 0)
        self.assertEqual(sheet.Hyperlinks.Count, 0)
        self.assertEqual(sheet.Shapes.Item(1).TextFrame2.TextRange.Text, "Contact [EMAIL] today")
        self.assertEqual(sheet.Shapes.Item(1).AlternativeText, "Box for [EMAIL]")
        self.assertEqual(sheet.Shapes.Item(2).Chart.ChartTitle.Text, "Calls to [PHONE]")
        self.assertEqual(sheet.PageSetup.CenterHeader, "Prepared for [EMAIL]")
        self.assertEqual(workbook.Worksheets.Item(2).values[(1, 1)], "Backup contact [EMAIL], SSN [SSN]")
        self.assertEqual(workbook.Names.Item(1).RefersTo, '="[EMAIL]"')
        self.assertEqual(workbook.BuiltinDocumentProperties.Item("Subject").Value, "Owner [EMAIL]")
        self.assertEqual(workbook.CustomDocumentProperties.Item(1).Value, "true")  # label metadata untouched
        self.assertEqual(workbook.CustomDocumentProperties.Item(2).Value, "[EMAIL]")
        self.assertTrue(workbook.RemovePersonalInformation)
        self.assertEqual(workbook.set_label_calls, [PUBLIC.label_id])
        self.assertGreaterEqual(report["masked"]["EMAIL"], 8)

        audit = json.dumps(result)
        self.assert_no_pii(audit)
        self.assert_no_pii(output.read_bytes().decode("latin-1"))

    def test_public_label_is_applied_only_after_validation_passes(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.Worksheets.Item(1).ignore_writes.add((2, 3))  # Excel "doesn't apply" one write
            return workbook
        self.register(factory)
        result = self.run_pipeline(source, "excel")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("sheet 1 C2: EMAIL", result["findings"])
        self.assertEqual(self.staged_document().set_label_calls, [])
        self.assertEqual(list(self.out.iterdir()), [])
        self.assert_staging_empty()
        self.assert_no_pii(json.dumps(result))

    def test_keep_classification_publishes_masked_restricted_copy(self):
        source = self.source("Customers.xlsx")
        self.register(build_workbook)
        result = self.run_pipeline(source, "excel", classification="keep")
        self.assertEqual(result["status"], "ok", result.get("message"))
        report = result["report"]
        self.assertTrue(report["output"].endswith("Customers_Masked.xlsx"))
        self.assertEqual(report["label_after"]["label_id"], RESTRICTED.label_id)
        self.assertEqual(report["output_state"]["protection"], "purview")
        self.assertEqual(report["validation"]["package_scan"], "not possible (output is encrypted)")
        self.assertEqual(self.staged_document().set_label_calls, [])

    def test_pivot_cache_blocks_by_default(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.pivot_caches.add(object())
            return workbook
        self.register(factory)
        result = self.run_pipeline(source, "excel")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("pivot cache", result["message"])
        self.assertEqual(self.staged_document().save_count, 0)
        self.assert_staging_empty()

    def test_pictures_block_unless_removed(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.Worksheets.Item(1).Shapes.add(fx.Shape(13))
            return workbook
        self.register(factory)
        self.assertEqual(self.run_pipeline(source, "excel")["status"], "blocked")

        self.store.clear()
        rules = PiiRules({"policies": {"embedded_content": "remove"}})
        result = self.run_pipeline(source, "excel", rules=rules)
        self.assertEqual(result["status"], "ok", result.get("message"))
        types = [s.Type for s in self.staged_document().Worksheets.Item(1).Shapes]
        self.assertNotIn(13, types)

    def test_protected_sheet_blocks(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.Worksheets.Item(2).ProtectContents = True
            return workbook
        self.register(factory)
        result = self.run_pipeline(source, "excel")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("Sheet 2 is protected", result["message"])

    def test_connections_block_by_default_and_warn_on_request(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.Connections.add(object())
            return workbook
        self.register(factory)
        self.assertEqual(self.run_pipeline(source, "excel")["status"], "blocked")
        self.store.clear()
        result = self.run_pipeline(source, "excel", rules=PiiRules({"policies": {"external_connections": "warn"}}))
        self.assertEqual(result["status"], "ok", result.get("message"))
        self.assertTrue(any("connection" in w for w in result["report"]["warnings"]))

    def test_wrong_source_label_fails_without_changes(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.label = UNCONFIGURED
            return workbook
        self.register(factory)
        result = self.run_pipeline(source, "excel")
        self.assertEqual(result["status"], "failed")
        self.assertIn("Expected one of the configured labels", result["message"])
        self.assertEqual(self.staged_document().save_count, 0)

    def test_internal_source_is_masked_then_relabeled_public(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.label = INTERNAL  # Same tenant, different label ID.
            return workbook
        self.register(factory)
        result = self.run_pipeline(source, "excel")
        self.assertEqual(result["status"], "ok", result.get("message"))
        self.assertEqual(result["report"]["label_before"]["label_id"], INTERNAL.label_id)
        self.assertEqual(result["report"]["label_after"]["label_id"], PUBLIC.label_id)
        self.assertEqual(self.staged_document().set_label_calls, [PUBLIC.label_id])

    def test_public_source_is_masked_without_a_label_change(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.label = PUBLIC
            return workbook
        self.register(factory)
        result = self.run_pipeline(source, "excel")
        self.assertEqual(result["status"], "ok", result.get("message"))
        self.assertEqual(self.staged_document().set_label_calls, [])
        self.assertEqual(result["report"]["label_after"]["label_id"], PUBLIC.label_id)
        self.assertEqual(self.staged_document().Worksheets.Item(1).values[(2, 3)], "[EMAIL]")

    def test_internal_classification(self):
        source = self.source("Customers.xlsx")
        self.register(build_workbook)
        result = self.run_pipeline(source, "excel", classification="internal")
        self.assertEqual(result["status"], "ok", result.get("message"))
        self.assertTrue(result["report"]["output"].endswith("Customers_Internal.xlsx"))
        self.assertEqual(result["report"]["label_after"]["label_id"], INTERNAL.label_id)
        self.assertEqual(self.staged_document().set_label_calls, [INTERNAL.label_id])

    def test_internal_classification_needs_the_internal_label(self):
        source = self.source("Customers.xlsx")
        self.register(build_workbook)
        result = self.run_pipeline(source, "excel", classification="internal", internal=None)
        self.assertEqual(result["status"], "failed")
        self.assertIn("needs the Internal label", result["message"])

    def test_read_only_open_reports_missing_edit_right(self):
        source = self.source("Customers.xlsx")
        app = fx.FakeOfficeApp(self.register(build_workbook), "excel")
        original_open = app.Open

        def open_read_only(path, *args):
            document = original_open(path, *args)
            document.ReadOnly = True
            return document
        app.Open = open_read_only
        result = self.run_pipeline(source, "excel", run_office=fx.fake_runner(app))
        self.assertEqual(result["status"], "blocked")
        self.assertIn("Edit/Save", result["message"])

    def test_public_output_still_encrypted_is_not_published(self):
        source = self.source("Customers.xlsx")

        def factory(path):
            workbook = build_workbook(path)
            workbook.restricted = PUBLIC  # The fake now encrypts on save under the Public label too.
            return workbook
        self.register(factory)
        result = self.run_pipeline(source, "excel")
        self.assertEqual(result["status"], "failed")
        self.assertIn("still encrypted", result["message"])
        self.assertEqual(list(self.out.iterdir()), [])

    def test_existing_output_is_never_overwritten(self):
        source = self.source("Customers.xlsx")
        (self.out / "Customers_Public.xlsx").write_bytes(b"keep me")
        self.register(build_workbook)
        result = self.run_pipeline(source, "excel")
        self.assertEqual(result["status"], "failed")
        self.assertEqual((self.out / "Customers_Public.xlsx").read_bytes(), b"keep me")


def build_document(path):
    body = fx.WordRange(
        f"Dear Avery Testwell, we wrote to {EMAIL} and called {PHONE}. Contact us. ",
        story_type=1,
        fields=[fx.Field(f'HYPERLINK "mailto:{EMAIL2}"', "Contact us"), fx.Field("PAGE", "1")],
        hidden=f" Internal: SSN {SSN}",
    )
    first_header = fx.WordRange(f"Account manager {EMAIL2}", story_type=7)
    header = fx.WordRange(f"Questions? Call {PHONE}", story_type=7, next_story=first_header)
    footnote = fx.WordRange(f"Card {CARD} on file", story_type=2)
    comments = fx.WordRange(f"Called {PHONE}, left message", story_type=4)
    document = fx.WordDocument(path, [body, header, footnote, comments], RESTRICTED, REGISTRY, RESTRICTED)
    document.Comments.add(fx.Note("comment"))
    document.Hyperlinks.add(fx.Link(address=f"mailto:{EMAIL}", display="Contact us"))
    document.Shapes.add(fx.WordShape(17, text=f"Text box: {EMAIL}", alt=f"Box {EMAIL}"))
    document.header_shapes.add(fx.WordShape(17, text=f"Header box: SSN {SSN}"))
    document.BuiltInDocumentProperties.values["Subject"] = fx.SimpleNamespace(Value=f"Case owner {EMAIL}")
    document.CustomDocumentProperties.add(fx.Prop(LABEL_PROPERTY, "true"))
    document.Variables.add(fx.SimpleNamespace(Value=f"merge:{EMAIL2}"))
    return document


class WordPipelineTests(PipelineCase):
    def test_masks_every_story_field_shape_and_property(self):
        source = self.source("Letter.docx")
        self.register(build_document)
        result = self.run_pipeline(source, "word")
        self.assertEqual(result["status"], "ok", result.get("message"))
        report = result["report"]
        self.assertEqual(report["label_after"]["label_id"], PUBLIC.label_id)
        self.assertEqual(report["validation"]["package_scan"], "passed")

        document = self.staged_document()
        body, header, footnote = document.stories[:3]
        self.assertEqual(body.holder.text, "Dear Avery Testwell, we wrote to [EMAIL] and called [PHONE]. Contact us. ")
        self.assertEqual(body.hidden.text, " Internal: SSN [SSN]")
        self.assertEqual([f.Code.Text for f in body.Fields], ["PAGE"])  # PII field unlinked
        self.assertEqual(header.holder.text, "Questions? Call [PHONE]")
        self.assertEqual(header.NextStoryRange.holder.text, "Account manager [EMAIL]")
        self.assertEqual(footnote.holder.text, "Card [CARD] on file")
        self.assertEqual([s.StoryType for s in document.stories], [1, 7, 2])  # comments removed
        self.assertEqual(document.Hyperlinks.Count, 0)
        self.assertEqual(document.Shapes.Item(1).TextFrame.TextRange.holder.text, "Text box: [EMAIL]")
        self.assertEqual(document.Shapes.Item(1).AlternativeText, "Box [EMAIL]")
        self.assertEqual(document.header_shapes.Item(1).TextFrame.TextRange.holder.text, "Header box: SSN [SSN]")
        self.assertEqual(document.BuiltInDocumentProperties.Item("Subject").Value, "Case owner [EMAIL]")
        self.assertEqual(document.CustomDocumentProperties.Item(1).Value, "true")
        self.assertEqual(document.Variables.Item(1).Value, "merge:[EMAIL]")
        self.assertFalse(document.TrackRevisions)
        self.assertTrue(document.RemovePersonalInformation)
        self.assert_no_pii(json.dumps(result))

    def test_tracked_changes_block_or_are_accepted_by_policy(self):
        source = self.source("Letter.docx")

        def factory(path):
            document = build_document(path)
            document.Revisions = fx.Revisions(3)
            return document
        self.register(factory)
        result = self.run_pipeline(source, "word")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("tracked change", result["message"])

        self.store.clear()
        result = self.run_pipeline(source, "word", rules=PiiRules({"policies": {"tracked_changes": "accept"}}))
        self.assertEqual(result["status"], "ok", result.get("message"))
        self.assertTrue(self.staged_document().Revisions.accepted)

    def test_editing_restrictions_block(self):
        source = self.source("Letter.docx")

        def factory(path):
            document = build_document(path)
            document.ProtectionType = 2
            return document
        self.register(factory)
        result = self.run_pipeline(source, "word")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("editing restrictions", result["message"])

    def test_inline_picture_blocks_by_default(self):
        source = self.source("Letter.docx")

        def factory(path):
            document = build_document(path)
            document.InlineShapes.add(fx.WordShape(3))
            return document
        self.register(factory)
        result = self.run_pipeline(source, "word")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("picture", result["message"])

    def test_export_pdf_from_sanitized_document(self):
        source = self.source("Letter.docx")
        self.register(build_document)
        result = self.run_pipeline(source, "word", export_pdf_copy=True)
        self.assertEqual(result["status"], "ok", result.get("message"))
        pdf = self.out / "Letter_Public.pdf"
        self.assertTrue(pdf.is_file())
        self.assertIn(result["report"]["pdf"]["validation"], {"passed", "skipped (PyMuPDF not installed)"})
        self.assertEqual(len(self.staged_document().exported), 1)

    def test_comments_masked_when_policy_keeps_them(self):
        source = self.source("Letter.docx")
        self.register(build_document)
        result = self.run_pipeline(source, "word", rules=PiiRules({"policies": {"comments": "mask"}}))
        self.assertEqual(result["status"], "ok", result.get("message"))
        comments = [s for s in self.staged_document().stories if s.StoryType == 4]
        self.assertEqual(comments[0].holder.text, "Called [PHONE], left message")


class PipelineRoutingTests(PipelineCase):
    def test_purview_pdf_is_blocked_with_requirements(self):
        path = self.root / "Scan.pdf"
        path.write_bytes(b"%PDF-1.7\n1 0 obj << /Filter /MicrosoftIRMServices >> endobj\n%%EOF\n")
        result = self.run_pipeline(path, "excel")
        self.assertEqual(result["status"], "blocked")
        for needed in ("EXTRACT", "OWNER", "user_impersonation", "UnifiedPolicy.User.Read", "Save as PDF"):
            self.assertIn(needed, result["message"])
        self.assertEqual(list(self.out.iterdir()), [])

    def test_extension_mismatch_is_blocked(self):
        path = self.root / "Report.xlsx"
        import zipfile
        with zipfile.ZipFile(path, "w") as package:
            package.writestr("[Content_Types].xml", "<Types>wordprocessingml</Types>")
        result = self.run_pipeline(path, "excel")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("content is word", result["message"])

    def test_password_encrypted_office_file_is_blocked(self):
        path = self.root / "Secret.docx"
        path.write_bytes(detect.OLE_MAGIC + "StrongEncryptionDataSpace".encode("utf-16-le"))
        result = self.run_pipeline(path, "word")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("password", result["message"])

    def test_one_failure_does_not_stop_the_batch(self):
        bad = self.root / "Scan.pdf"
        bad.write_bytes(b"%PDF-1.7\n/MicrosoftIRMServices\n")
        good = self.source("Customers.xlsx")
        self.register(build_workbook)
        app = fx.FakeOfficeApp(self.store, "excel")
        results = sanitize.process([bad, good], PiiRules(), RESTRICTED, PUBLIC, "ticket", output_dir=self.out,
                                   staging_dir=self.staging, run_office=fx.fake_runner(app))
        self.assertEqual([r["status"] for r in results], ["blocked", "ok"])


if __name__ == "__main__":
    unittest.main()
