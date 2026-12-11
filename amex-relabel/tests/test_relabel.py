"""Tests that run anywhere (no Windows or Office). Fake COM objects mirror the Office object model."""

from dataclasses import asdict
import functools
import json
import logging
from pathlib import Path
import sys
import tempfile
import threading
from types import SimpleNamespace
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import make_synthetic  # noqa: E402
import relabel  # noqa: E402

RESTRICTED = relabel.Label("AMEX Restricted", "aaaaaaaa-aaaa-4aaa-aaaa-aaaaaaaaaaaa",
                           "cccccccc-cccc-4ccc-cccc-cccccccccccc")
PUBLIC = relabel.Label("AMEX Public", "bbbbbbbb-bbbb-4bbb-bbbb-bbbbbbbbbbbb", RESTRICTED.site_id)
INTERNAL = relabel.Label("AMEX Internal", "dddddddd-dddd-4ddd-dddd-dddddddddddd", RESTRICTED.site_id)
ENCRYPTED_BYTES = relabel.OLE_MAGIC + b"synthetic encrypted restricted file"
PLAIN_BYTES = relabel.ZIP_MAGIC + b"synthetic unencrypted file"
PDF_PLAIN = b"%PDF-1.7\n1 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n"
PDF_PASSWORD = b"%PDF-1.7\n1 0 obj\n<< >>\nendobj\ntrailer\n<< /Root 1 0 R /Encrypt 5 0 R >>\n%%EOF\n"
PDF_PURVIEW = (b"%PDF-1.7\n1 0 obj\n<< /Type /EmbeddedFile >>\n"
               b"(MicrosoftIRMServices Protected PDF.pdf)\nendobj\n%%EOF\n")


class FakeComError(Exception):
    """Shaped like pywintypes.com_error."""

    def __init__(self, hresult, description, scode=None):
        super().__init__(hresult, "Exception occurred.", (0, "Microsoft Office", description, None, 0, scode), None)
        self.hresult = hresult
        self.strerror = "Exception occurred."
        self.excepinfo = (0, "Microsoft Office", description, None, 0, scode)
        self.argerror = None


class FakeOffice:
    """Shared state: the labels Office 'sees' per file, and policy behavior."""

    def __init__(self):
        self.labels = {}                 # path -> Label | None
        self.default_label = RESTRICTED
        self.policy_denies = False
        self.ignore_set_label = False
        self.public_stays_encrypted = False
        self.hang_on_open = False
        self.preexisting_documents = 0
        self.released = threading.Event()
        self.quit_calls = []
        self.terminated = []
        self.started = []
        self.on_open = None
        self.last_justification = None

    def label_for(self, path):
        return self.labels.get(path, self.default_label)


class FakeLabelInfo:
    def __init__(self, label=None):
        self.LabelId = label.label_id if label else ""
        self.SiteId = label.site_id if label else ""
        self.LabelName = label.name if label else ""
        self.AssignmentMethod = -1
        self.IsEnabled = bool(label)
        self.Justification = ""


class FakeSensitivityLabel:
    def __init__(self, document):
        self.document = document

    def GetLabel(self):
        return FakeLabelInfo(self.document.label)

    def CreateLabelInfo(self):
        return FakeLabelInfo()

    def SetLabel(self, info, context):
        office = self.document.office
        if office.policy_denies:
            raise FakeComError(0x80020009, "The label change is blocked by policy.", 0x80070005)
        assert info.AssignmentMethod == relabel.MSO_ASSIGNMENT_METHOD_PRIVILEGED
        assert info.Justification
        office.last_justification = info.Justification
        if not office.ignore_set_label:
            self.document.label = relabel.Label(info.LabelName, info.LabelId, info.SiteId)
            self.document.Saved = False


class FakeDocument:
    def __init__(self, office, path, read_only):
        self.office, self.path, self.ReadOnly = office, path, read_only
        self.label = office.label_for(path)
        self.Saved = True
        self.SensitivityLabel = FakeSensitivityLabel(self)

    def Save(self):
        assert not self.ReadOnly
        self.office.labels[self.path] = self.label
        maskable = self.label is not None and (self.label.matches(PUBLIC) or self.label.matches(INTERNAL))
        encrypted = not maskable or self.office.public_stays_encrypted
        Path(self.path).write_bytes(ENCRYPTED_BYTES if encrypted else PLAIN_BYTES)
        self.Saved = True

    def Close(self, save_changes):
        assert not save_changes  # Excel passes False, Word passes wdDoNotSaveChanges (0).


class FakeDocuments:
    """Stands in for Excel's Workbooks and Word's Documents."""

    def __init__(self, office):
        self.office = office
        self.items = [object()] * office.preexisting_documents

    @property
    def Count(self):
        return len(self.items)

    def __call__(self, index):
        return self.items[index - 1]

    def Open(self, path, *args):
        # Excel: (Filename, UpdateLinks, ReadOnly, ...); Word: (FileName, ConfirmConversions, ReadOnly, ...)
        if self.office.hang_on_open:
            self.office.released.wait(10)
            raise FakeComError(0x800706BA, "The RPC server is unavailable.")
        if self.office.on_open:
            self.office.on_open(path, args)
        document = FakeDocument(self.office, path, args[1])
        self.items.append(document)
        return document

    def Add(self):
        document = FakeDocument(self.office, "New", False)
        self.items.append(document)
        return document


class FakeApp:
    def __init__(self, office, progid):
        self.office, self.progid = office, progid
        self.Workbooks = self.Documents = FakeDocuments(office)
        self.Visible = office.preexisting_documents > 0
        self.Hwnd = 1
        self.Caption = ""

    def Quit(self, *args):
        self.office.quit_calls.append((self.progid, args))


class FakeBackend:
    missing = None

    def __init__(self, office):
        self.office = office
        self.initialized = 0
        self.uninitialized = 0
        self.apps = []

    def initialize(self):
        self.initialized += 1

    def uninitialize(self):
        self.uninitialized += 1

    def start(self, progid):
        self.office.started.append(progid)
        app = FakeApp(self.office, progid)
        self.apps.append(app)
        return app

    def pid_from_hwnd(self, hwnd):
        return 4242

    def pid_from_window(self, window_class, caption):
        assert window_class == "OpusApp"
        assert caption == self.apps[-1].Caption and caption.startswith("amex-relabel-")
        return 5151

    def pump(self):
        pass

    def terminate(self, pid):
        self.office.terminated.append(pid)
        self.office.released.set()

    def wait_for_exit(self, pid, seconds):
        return True


class Base(unittest.TestCase):
    suffix = ".xlsx"

    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.staging = self.folder / "staging"
        self.source = self.folder / f"Synthetic Résumé{self.suffix}"
        self.source.write_bytes(ENCRYPTED_BYTES)
        self.output = self.folder / f"Synthetic Résumé_Public{self.suffix}"
        self.office = FakeOffice()
        self.backend = FakeBackend(self.office)
        self.run_office = functools.partial(relabel.run_in_office, backend_factory=lambda: self.backend)
        logging.disable(logging.CRITICAL)
        self.addCleanup(logging.disable, logging.NOTSET)

    def relabel(self, source=None, **kwargs):
        options = dict(staging_dir=self.staging, run_office=self.run_office)
        options.update(kwargs)
        return relabel.relabel(source or self.source, RESTRICTED, PUBLIC, "  Approved synthetic test  ", **options)

    def assert_only_source_left(self):
        self.assertEqual(sorted(p.name for p in self.folder.iterdir() if p.is_file()), [self.source.name])
        self.assertEqual(list(self.staging.iterdir()) if self.staging.exists() else [], [])
        self.assertEqual(self.source.read_bytes(), ENCRYPTED_BYTES)


class RelabelFlowTests(Base):
    def test_success_publishes_verified_unencrypted_copy_and_keeps_source(self):
        report = self.relabel()
        self.assertEqual(report["output"], str(self.output))
        self.assertEqual(report["app"], "Excel")
        self.assertEqual(self.office.started, ["Excel.Application"])
        self.assertEqual(self.output.read_bytes(), PLAIN_BYTES)
        self.assertEqual(self.source.read_bytes(), ENCRYPTED_BYTES)
        self.assertEqual(report["label_before"], asdict(RESTRICTED))
        self.assertEqual(report["label_after"], asdict(PUBLIC))
        self.assertEqual((report["source_container"], report["output_container"]), ("ole", "zip"))
        self.assertTrue(report["source_unchanged"])
        self.assertEqual(report["justification"], "Approved synthetic test")
        self.assertEqual(self.office.last_justification, "Approved synthetic test")
        self.assertEqual(list(self.staging.iterdir()), [])
        self.assertEqual((self.backend.initialized, self.backend.uninitialized), (1, 1))
        self.assertEqual(self.office.quit_calls, [("Excel.Application", ())])

    def test_source_is_only_opened_through_a_staging_copy(self):
        opened = []
        self.office.on_open = lambda path, args: opened.append((Path(path).parent, args[1]))
        self.relabel()
        self.assertEqual(opened, [(self.staging, False), (self.staging, True)])

    def test_output_dir_option(self):
        out = self.folder / "out"
        out.mkdir()
        report = self.relabel(output_dir=out)
        self.assertEqual(Path(report["output"]).parent, out)

    def test_wrong_source_label_publishes_nothing(self):
        self.office.default_label = relabel.Label("AMEX Internal", "dddddddd-dddd-4ddd-dddd-dddddddddddd",
                                                  RESTRICTED.site_id)
        with self.assertRaisesRegex(relabel.RelabelError, "Expected the configured Restricted label"):
            self.relabel()
        self.assert_only_source_left()

    def test_already_public(self):
        self.office.default_label = PUBLIC
        with self.assertRaisesRegex(relabel.RelabelError, "already has the AMEX Public label"):
            self.relabel()
        self.assert_only_source_left()

    def test_internal_file_is_skipped_because_the_masker_can_read_it(self):
        self.office.default_label = INTERNAL
        with self.assertRaisesRegex(relabel.AlreadyMaskable, "AMEX Internal label, which your masking app"):
            self.relabel(maskable=[INTERNAL])
        self.assert_only_source_left()

    def test_restricted_to_internal_target(self):
        report = relabel.relabel(self.source, RESTRICTED, INTERNAL, "Approved", staging_dir=self.staging,
                                 run_office=self.run_office, maskable=[PUBLIC], output_tag="Internal")
        output = self.folder / f"{self.source.stem}_Internal{self.suffix}"
        self.assertEqual(report["output"], str(output))
        self.assertEqual(report["label_after"]["label_id"], INTERNAL.label_id)
        self.assertEqual(report["label_after"]["site_id"], RESTRICTED.site_id)
        self.assertEqual(output.read_bytes(), PLAIN_BYTES)

    def test_public_file_is_skipped_when_target_is_internal(self):
        self.office.default_label = PUBLIC
        with self.assertRaises(relabel.AlreadyMaskable):
            relabel.relabel(self.source, RESTRICTED, INTERNAL, "Approved", staging_dir=self.staging,
                            run_office=self.run_office, maskable=[PUBLIC], output_tag="Internal")
        self.assert_only_source_left()

    def test_unlabeled_file(self):
        self.office.default_label = None
        with self.assertRaisesRegex(relabel.RelabelError, "no sensitivity label"):
            self.relabel()
        self.assert_only_source_left()

    def test_policy_rejection_reports_codes(self):
        self.office.policy_denies = True
        with self.assertRaises(relabel.OfficeError) as caught:
            self.relabel()
        message = str(caught.exception)
        self.assertIn("did not accept the Public label", message)
        self.assertIn("scode=0x80070005", message)
        self.assertIn("Access denied", message)
        self.assert_only_source_left()
        self.assertEqual(len(self.office.quit_calls), 1)

    def test_label_never_confirmed(self):
        self.office.ignore_set_label = True
        with patch.object(relabel, "LABEL_CONFIRM_SECONDS", 0.3):
            with self.assertRaisesRegex(relabel.RelabelError, "did not confirm the Public label"):
                self.relabel()
        self.assert_only_source_left()

    def test_still_encrypted_output_is_not_published_by_default(self):
        self.office.public_stays_encrypted = True
        with self.assertRaisesRegex(relabel.RelabelError, "still an encrypted container"):
            self.relabel()
        self.assert_only_source_left()

    def test_still_encrypted_output_can_be_allowed_explicitly(self):
        self.office.public_stays_encrypted = True
        report = self.relabel(allow_encrypted_output=True)
        self.assertEqual(report["output_container"], "ole")
        self.assertTrue(self.output.is_file())

    def test_name_mismatch_only_warns(self):
        self.office.default_label = relabel.Label("AEXP Restricted", RESTRICTED.label_id, RESTRICTED.site_id)
        logging.disable(logging.NOTSET)
        with self.assertLogs("relabel", level="WARNING") as logs:
            self.relabel()
        self.assertTrue(any("Only the IDs are enforced" in line for line in logs.output))
        self.assertTrue(self.output.is_file())

    def test_existing_output_stops_before_office_runs(self):
        self.output.write_bytes(b"existing")
        with self.assertRaisesRegex(relabel.RelabelError, "already exists"):
            self.relabel(run_office=lambda *a: self.fail("Office should not run"))
        self.assertEqual(self.output.read_bytes(), b"existing")

    def test_output_created_concurrently_is_not_overwritten(self):
        def on_open(path, args):
            if args[1]:  # The verification reopen happens just before publishing.
                self.output.write_bytes(b"concurrent")
        self.office.on_open = on_open
        with self.assertRaisesRegex(relabel.RelabelError, "already exists"):
            self.relabel()
        self.assertEqual(self.output.read_bytes(), b"concurrent")

    def test_empty_justification_stops_before_office_runs(self):
        with self.assertRaisesRegex(relabel.RelabelError, "justification"):
            relabel.relabel(self.source, RESTRICTED, PUBLIC, "  ", staging_dir=self.staging,
                            run_office=lambda *a: self.fail("Office should not run"))

    def test_changed_source_is_reported(self):
        def on_open(path, args):
            self.source.write_bytes(ENCRYPTED_BYTES + b"changed")
        self.office.on_open = on_open
        with self.assertRaisesRegex(relabel.RelabelError, "source file changed"):
            self.relabel()


class WordFlowTests(Base):
    suffix = ".docx"

    def test_word_file_is_relabeled_by_word(self):
        report = self.relabel()
        self.assertEqual(report["app"], "Word")
        self.assertEqual(self.office.started, ["Word.Application"])
        self.assertEqual(self.output.read_bytes(), PLAIN_BYTES)
        self.assertEqual(report["label_after"], asdict(PUBLIC))
        self.assertEqual(self.source.read_bytes(), ENCRYPTED_BYTES)
        # Word quits with wdDoNotSaveChanges.
        self.assertEqual(self.office.quit_calls, [("Word.Application", (0,))])

    def test_word_process_found_by_unique_caption_for_timeouts(self):
        self.office.hang_on_open = True
        with patch.object(relabel, "TERMINATE_JOIN_SECONDS", 5):
            with self.assertRaisesRegex(relabel.RelabelError, "Word did not finish"):
                self.relabel(timeout=0.2)
        self.assertEqual(self.office.terminated, [5151])

    def test_word_policy_rejection(self):
        self.office.policy_denies = True
        with self.assertRaisesRegex(relabel.OfficeError, "did not accept the Public label"):
            self.relabel()
        self.assert_only_source_left()

    def test_inspect_word_file(self):
        report = relabel.inspect(self.source, run_office=self.run_office)
        self.assertEqual((report["type"], report["label"], report["container"]), ("Word", asdict(RESTRICTED), "ole"))


class PdfTests(Base):
    def write_pdf(self, name, content):
        path = self.folder / name
        path.write_bytes(content)
        return path

    def test_pdf_protection_states(self):
        self.assertEqual(relabel.file_container(self.write_pdf("a.pdf", PDF_PLAIN)), "pdf")
        self.assertEqual(relabel.file_container(self.write_pdf("b.pdf", PDF_PASSWORD)), "pdf-encrypted")
        self.assertEqual(relabel.file_container(self.write_pdf("c.pdf", PDF_PURVIEW)), "pdf-protected")

    def test_pdf_marker_split_across_read_chunks(self):
        path = self.write_pdf("d.pdf", b"%PDF-1.7\n" + b"x" * 50 + relabel.PDF_IRM_MARKER + b"\n%%EOF")
        self.assertEqual(relabel.pdf_protection(path, chunk_size=16), "pdf-protected")

    def test_inspect_pdf_needs_no_office(self):
        path = self.write_pdf("e.pdf", PDF_PURVIEW)
        report = relabel.inspect(path, run_office=lambda *a: self.fail("Office should not run for PDFs"))
        self.assertEqual((report["type"], report["label_readable"], report["container"]),
                         ("PDF", False, "pdf-protected"))

    def test_relabel_pdf_explains_supported_routes(self):
        path = self.write_pdf("f.pdf", PDF_PURVIEW)
        with self.assertRaisesRegex(relabel.RelabelError, "cannot change a PDF's sensitivity label"):
            relabel.relabel(path, RESTRICTED, PUBLIC, "x", run_office=lambda *a: self.fail("no Office"))
        self.assertEqual(path.read_bytes(), PDF_PURVIEW)


class BatchTests(Base):
    def test_mixed_batch_continues_after_failures_and_lists_pdfs(self):
        word = self.folder / "Letter.docx"
        word.write_bytes(ENCRYPTED_BYTES)
        pdf = self.folder / "Scan.pdf"
        pdf.write_bytes(PDF_PURVIEW)
        already = self.folder / "Done.xlsx"
        already.write_bytes(ENCRYPTED_BYTES)
        # The staging copy has a random name, so mark "Done" by watching which source is staged.
        staged = {}
        real_copy = relabel.shutil.copy2

        def copy2(src, dst, *a, **k):
            staged[str(dst)] = Path(src).name
            return real_copy(src, dst, *a, **k)

        self.office.label_for = lambda path: self.office.labels.get(
            path, PUBLIC if staged.get(path) == "Done.xlsx" else RESTRICTED)
        with patch.object(relabel.shutil, "copy2", copy2):
            results = relabel.relabel_many(
                [self.source, already, word, pdf], RESTRICTED, PUBLIC, "Approved",
                staging_dir=self.staging, run_office=self.run_office)
        statuses = [(Path(r["source"]).name, r["status"]) for r in results]
        self.assertEqual(statuses, [(self.source.name, "ok"), ("Done.xlsx", "skipped"),
                                    ("Letter.docx", "ok"), ("Scan.pdf", "manual")])
        self.assertIn("already has the AMEX Public label", results[1]["message"])
        self.assertTrue((self.folder / "Letter_Public.docx").is_file())
        self.assertEqual(results[3]["container"], "pdf-protected")

    def test_expand_paths_from_folders(self):
        (self.folder / "Letter.docx").write_bytes(ENCRYPTED_BYTES)
        (self.folder / "Scan.pdf").write_bytes(PDF_PLAIN)
        (self.folder / "notes.txt").write_text("ignored")
        (self.folder / "~$lock.xlsx").write_bytes(b"")
        (self.folder / "Old_Public.xlsx").write_bytes(PLAIN_BYTES)
        sub = self.folder / "sub"
        sub.mkdir()
        (sub / "Deep.xlsm").write_bytes(ENCRYPTED_BYTES)
        paths, errors = relabel.expand_paths([str(self.folder)])
        self.assertEqual(sorted(p.name for p in paths), ["Letter.docx", "Scan.pdf", self.source.name])
        self.assertEqual(errors, {})
        paths, _ = relabel.expand_paths([str(self.folder)], recursive=True)
        self.assertIn("Deep.xlsm", [p.name for p in paths])

    def test_expand_paths_reports_bad_entries_without_stopping(self):
        legacy = self.folder / "old.doc"
        legacy.write_bytes(b"x")
        paths, errors = relabel.expand_paths([str(self.source), str(legacy), str(self.folder / "missing.docx")])
        self.assertEqual(paths, [self.source.resolve()])
        self.assertIn("Save it as .docx", errors[str(legacy)])
        self.assertIn("does not exist", errors[str(self.folder / "missing.docx")])


class OfficeRunnerTests(Base):
    def test_timeout_stops_only_the_dedicated_excel(self):
        self.office.hang_on_open = True
        with patch.object(relabel, "TERMINATE_JOIN_SECONDS", 5):
            with self.assertRaisesRegex(relabel.RelabelError, "did not finish within 0.2 seconds"):
                relabel.run_in_office(relabel.inspect_task(relabel.EXCEL, str(self.source)), relabel.EXCEL, 0.2,
                                      backend_factory=lambda: self.backend)
        self.assertEqual(self.office.terminated, [4242])

    def test_office_already_in_use_is_never_closed_or_killed(self):
        self.office.preexisting_documents = 1
        for office_app in (relabel.EXCEL, relabel.WORD):
            with self.subTest(app=office_app.name):
                with self.assertRaisesRegex(relabel.RelabelError, "already in use"):
                    relabel.run_in_office(relabel.inspect_task(office_app, str(self.source)), office_app, 5,
                                          backend_factory=lambda: self.backend)
        self.assertEqual(self.office.quit_calls, [])
        self.assertEqual(self.office.terminated, [])

    def test_unexpected_error_keeps_type_and_codes(self):
        def task(app, backend):
            raise FakeComError(0x80020006, None)
        with self.assertRaises(relabel.OfficeError) as caught:
            relabel.run_in_office(task, relabel.EXCEL, 5, backend_factory=lambda: self.backend)
        self.assertIn("hresult=0x80020006", str(caught.exception))
        self.assertIn("built-in sensitivity labeling", str(caught.exception))
        self.assertEqual(len(self.office.quit_calls), 1)

    def test_missing_pid_still_runs_but_cannot_kill(self):
        self.backend.pid_from_hwnd = lambda hwnd: None
        result = relabel.run_in_office(lambda app, backend: "done", relabel.EXCEL, 5,
                                       backend_factory=lambda: self.backend)
        self.assertEqual(result, "done")

    def test_run_in_excel_compatibility_wrapper(self):
        result = relabel.run_in_excel(lambda app, backend: app.progid, 5, backend_factory=lambda: self.backend)
        self.assertEqual(result, "Excel.Application")

    def test_win32_error_description(self):
        error = SimpleNamespace(winerror=5, funcname="CreateJobObject", strerror="Access is denied.")
        text = relabel.describe_exception(error)
        self.assertIn("winerror=5", text)
        self.assertIn("CreateJobObject", text)
        self.assertIn("endpoint-security", text)

    def test_inspect_reports_label_and_encryption(self):
        report = relabel.inspect(self.source, run_office=self.run_office)
        self.assertEqual(report["label"], asdict(RESTRICTED))
        self.assertEqual(report["container"], "ole")

    def test_inspect_unlabeled_file(self):
        self.office.default_label = None
        self.assertIsNone(relabel.inspect(self.source, run_office=self.run_office)["label"])


class HelperTests(Base):
    def test_unsupported_extension(self):
        path = self.folder / "notes.txt"
        path.touch()
        with self.assertRaisesRegex(relabel.RelabelError, "supported files are"):
            relabel.document_path(str(path))

    def test_legacy_formats_explain_conversion(self):
        for name, target in (("legacy.xls", ".xlsx"), ("legacy.doc", ".docx")):
            path = self.folder / name
            path.touch()
            with self.assertRaisesRegex(relabel.RelabelError, f"Save it as \\{target}"):
                relabel.document_path(str(path))

    def test_missing_file(self):
        with self.assertRaisesRegex(relabel.RelabelError, "does not exist"):
            relabel.document_path(str(self.folder / "missing.xlsx"))

    def test_office_lock_file(self):
        path = self.folder / "~$example.docx"
        path.touch()
        with self.assertRaises(relabel.RelabelError):
            relabel.document_path(str(path))

    def test_quoted_unicode_path(self):
        self.assertEqual(relabel.document_path(f' "{self.source}" '), self.source.resolve())

    def test_office_app_selection(self):
        self.assertIs(relabel.office_app_for(Path("a.XLSB")), relabel.EXCEL)
        self.assertIs(relabel.office_app_for(Path("a.dotm")), relabel.WORD)

    def test_braced_guids_from_office_are_accepted(self):
        info = SimpleNamespace(LabelName="", LabelId="{" + RESTRICTED.label_id.upper() + "}",
                               SiteId=RESTRICTED.site_id)
        document = SimpleNamespace(SensitivityLabel=SimpleNamespace(GetLabel=lambda: info))
        self.assertTrue(relabel.read_label(document, "label").matches(RESTRICTED))

    def test_invalid_identifier_reported(self):
        info = SimpleNamespace(LabelName="x", LabelId=RESTRICTED.label_id, SiteId="not-a-guid")
        document = SimpleNamespace(SensitivityLabel=SimpleNamespace(GetLabel=lambda: info))
        with self.assertRaisesRegex(relabel.RelabelError, "invalid SiteId"):
            relabel.read_label(document, "label")

    def test_file_container(self):
        self.assertEqual(relabel.file_container(self.source), "ole")
        plain = self.folder / "plain.xlsx"
        plain.write_bytes(PLAIN_BYTES)
        self.assertEqual(relabel.file_container(plain), "zip")

    def test_python_read_check_on_real_synthetic_files(self):
        xlsx = make_synthetic.build(self.folder / "syn.xlsx", 5)
        docx_path = make_synthetic.build_docx(self.folder / "syn.docx", 5)
        self.assertEqual(relabel.file_container(xlsx), "zip")
        self.assertEqual(relabel.file_container(docx_path), "zip")
        self.assertIn(relabel.check_python_can_read(xlsx), {"ok (openpyxl)", "skipped (library not installed)"})
        self.assertIn(relabel.check_python_can_read(docx_path),
                      {"ok (python-docx)", "skipped (library not installed)"})

    def test_load_profile_is_guid_based(self):
        profile = self.folder / "labels.json"
        renamed = relabel.Label("Anything", RESTRICTED.label_id, RESTRICTED.site_id)
        profile.write_text(json.dumps({"restricted": asdict(renamed), "public": asdict(PUBLIC)}), encoding="utf-8-sig")
        self.assertEqual(relabel.load_profile(profile), (renamed, PUBLIC))

    def test_profile_rejects_other_tenant_and_same_label(self):
        with self.assertRaisesRegex(relabel.RelabelError, "same tenant"):
            relabel.validate_profile(RESTRICTED, relabel.Label("p", PUBLIC.label_id, PUBLIC.label_id))
        with self.assertRaisesRegex(relabel.RelabelError, "different label IDs"):
            relabel.validate_profile(RESTRICTED, RESTRICTED)

    def write_profile(self, **labels):
        profile = self.folder / "labels.json"
        profile.write_text(json.dumps({k: (asdict(v) if isinstance(v, relabel.Label) else v)
                                       for k, v in labels.items()}), encoding="utf-8")
        return profile

    def test_load_labels_with_internal(self):
        labels = relabel.load_labels(self.write_profile(restricted=RESTRICTED, internal=INTERNAL, public=PUBLIC))
        self.assertEqual(labels.internal, INTERNAL)
        self.assertEqual(labels.kind_of(RESTRICTED), "restricted")
        self.assertEqual(labels.kind_of(INTERNAL), "internal")
        self.assertEqual(labels.kind_of(PUBLIC), "public")
        self.assertIsNone(labels.kind_of(relabel.Label("x", "eeeeeeee-eeee-4eee-eeee-eeeeeeeeeeee", RESTRICTED.site_id)))
        self.assertEqual(labels.maskable(), [INTERNAL, PUBLIC])
        self.assertEqual(relabel.load_profile(self.folder / "labels.json"), (RESTRICTED, PUBLIC))

    def test_internal_is_optional_and_placeholders_are_ignored(self):
        self.assertIsNone(relabel.load_labels(self.write_profile(restricted=RESTRICTED, public=PUBLIC)).internal)
        placeholder = {"name": "AMEX Internal", "label_id": "REPLACE_WITH_INTERNAL_LABEL_GUID",
                       "site_id": "REPLACE_WITH_TENANT_GUID"}
        labels = relabel.load_labels(self.write_profile(restricted=RESTRICTED, internal=placeholder, public=PUBLIC))
        self.assertIsNone(labels.internal)
        with self.assertRaisesRegex(relabel.RelabelError, "not configured"):
            labels.get("internal")

    def test_internal_must_share_tenant_and_have_its_own_id(self):
        same_id = relabel.Label("AMEX Internal", PUBLIC.label_id, PUBLIC.site_id)
        with self.assertRaisesRegex(relabel.RelabelError, "Internal labels must have different label IDs"):
            relabel.load_labels(self.write_profile(restricted=RESTRICTED, internal=same_id, public=PUBLIC))
        other_tenant = relabel.Label("AMEX Internal", INTERNAL.label_id, "ffffffff-ffff-4fff-ffff-ffffffffffff")
        with self.assertRaisesRegex(relabel.RelabelError, "same tenant"):
            relabel.load_labels(self.write_profile(restricted=RESTRICTED, internal=other_tenant, public=PUBLIC))

    def test_other_label_ids_are_recognized(self):
        extra = "eeeeeeee-eeee-4eee-eeee-eeeeeeeeeeee"
        record = dict(asdict(RESTRICTED), other_label_ids=[extra])
        labels = relabel.load_labels(self.write_profile(restricted=record, public=PUBLIC))
        from_file = relabel.Label("AMEX Restricted", extra, RESTRICTED.site_id)
        self.assertEqual(labels.kind_of(from_file), "restricted")
        self.assertTrue(from_file.matches(labels.restricted))
        with self.assertRaisesRegex(relabel.RelabelError, "list of GUIDs"):
            relabel.load_labels(self.write_profile(restricted=dict(asdict(RESTRICTED), other_label_ids=extra),
                                                   public=PUBLIC))

    def test_missing_profile(self):
        with self.assertRaisesRegex(relabel.RelabelError, "Label configuration file is missing"):
            relabel.load_profile(self.folder / "labels.json")

    def test_example_profile_needs_real_guids(self):
        with self.assertRaisesRegex(relabel.RelabelError, "invalid LabelId"):
            relabel.load_profile(relabel.HERE / "labels.example.json")

    def test_report_is_written_as_json(self):
        report = self.relabel()
        path = relabel.write_report(report, self.folder / "reports")
        self.assertEqual(json.loads(path.read_text(encoding="utf-8"))["output_sha256"], report["output_sha256"])


class MainTests(Base):
    def setUp(self):
        super().setUp()
        for name in ("setup_logging", "require_windows"):
            patcher = patch.object(relabel, name, return_value=self.folder)
            patcher.start()
            self.addCleanup(patcher.stop)
        patcher = patch.object(relabel, "write_report", return_value=self.folder / "r.json")
        self.write_report = patcher.start()
        self.addCleanup(patcher.stop)

    def fake_report(self, source, *args, **kwargs):
        return {"label_after": asdict(PUBLIC), "output_container": "zip",
                "output": str(source.with_name(f"{source.stem}_Public{source.suffix}"))}

    def test_legacy_inspect_flag(self):
        with patch.object(relabel, "inspect", return_value={"path": "x", "type": "Excel", "label": None,
                                                            "label_readable": True, "container": "ole"}) as run:
            self.assertEqual(relabel.main(["--inspect", str(self.source)]), 0)
        run.assert_called_once()

    def test_relabel_command(self):
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel", side_effect=self.fake_report) as run:
            code = relabel.main(["relabel", str(self.source), "--justification", "Approved"])
        self.assertEqual(code, 0)
        self.assertEqual(run.call_args.args[3], "Approved")

    def test_relabel_command_with_internal_target(self):
        labels = relabel.LabelSet(RESTRICTED, PUBLIC, INTERNAL)
        with patch.object(relabel, "load_labels", return_value=labels), \
                patch.object(relabel, "relabel", side_effect=self.fake_report) as run:
            code = relabel.main(["relabel", str(self.source), "--justification", "Approved", "--target", "internal"])
        self.assertEqual(code, 0)
        self.assertEqual(run.call_args.args[2], INTERNAL)
        self.assertEqual(run.call_args.kwargs["output_tag"], "Internal")
        self.assertEqual(run.call_args.kwargs["maskable"], [PUBLIC])

    def test_skipped_files_do_not_fail_the_run(self):
        labels = relabel.LabelSet(RESTRICTED, PUBLIC, INTERNAL)
        with patch.object(relabel, "load_labels", return_value=labels), \
                patch.object(relabel, "relabel", side_effect=relabel.AlreadyMaskable("already Internal")):
            code = relabel.main(["relabel", str(self.source), "--justification", "Approved"])
        self.assertEqual(code, 0)
        self.assertEqual(self.write_report.call_args.args[0]["results"][0]["status"], "skipped")

    def test_folder_with_pdf_returns_manual_exit_code(self):
        (self.folder / "Scan.pdf").write_bytes(PDF_PURVIEW)
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel", side_effect=self.fake_report):
            code = relabel.main(["relabel", str(self.folder), "--justification", "Approved"])
        self.assertEqual(code, 2)
        results = self.write_report.call_args.args[0]["results"]
        self.assertEqual(sorted(r["status"] for r in results), ["manual", "ok"])

    def test_pdf_only_relabel_needs_no_config(self):
        pdf = self.folder / "Scan.pdf"
        pdf.write_bytes(PDF_PLAIN)
        with patch.object(relabel, "load_labels", side_effect=AssertionError("not needed")):
            self.assertEqual(relabel.main(["relabel", str(pdf)]), 2)

    def test_inspect_pdf_and_office_together(self):
        pdf = self.folder / "Scan.pdf"
        pdf.write_bytes(PDF_PASSWORD)
        office_report = {"path": str(self.source), "type": "Excel", "label": asdict(RESTRICTED),
                         "label_readable": True, "container": "ole"}
        real_inspect = relabel.inspect

        def fake_inspect(path, **kwargs):
            return real_inspect(path) if path.suffix == ".pdf" else office_report
        with patch.object(relabel, "inspect", side_effect=fake_inspect):
            self.assertEqual(relabel.main(["inspect", str(self.source), str(pdf)]), 0)

    def test_run_config_used_without_arguments(self):
        config = dict(relabel.RUN_CONFIG, mode="inspect", paths=[str(self.source)])
        with patch.dict(relabel.RUN_CONFIG, config), \
                patch.object(relabel, "inspect", return_value={"path": "x", "type": "Excel",
                                                               "label": asdict(RESTRICTED),
                                                               "label_readable": True, "container": "ole"}):
            self.assertEqual(relabel.main([]), 0)

    def test_failure_returns_1(self):
        with patch.object(relabel, "load_labels", side_effect=relabel.RelabelError("bad config")):
            self.assertEqual(relabel.main(["relabel", str(self.source), "--justification", "x"]), 1)

    def test_bad_path_returns_1_but_processes_others(self):
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel", side_effect=self.fake_report) as run:
            code = relabel.main(["relabel", str(self.source), str(self.folder / "nope.docx"),
                                 "--justification", "x"])
        self.assertEqual(code, 1)
        run.assert_called_once()


if __name__ == "__main__":
    unittest.main()
