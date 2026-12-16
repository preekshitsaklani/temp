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
import importlib.util
import unittest
import zipfile
import zlib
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
        self.exports = []                # (document label, ExportAsFixedFormat args)
        self.pdf_mode = "plain"          # plain | flate | none | encrypted | nothing | error
        self.pdf_label = None            # Label written into the PDF (default: the document's label)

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

    def ExportAsFixedFormat(self, *args):
        # Word: (OutputFileName, ExportFormat, ...); Excel: (Type, Filename, ...)
        office = self.office
        office.exports.append((self.label, args))
        if office.pdf_mode == "error":
            raise FakeComError(0x800A11FD, "The export failed because this feature is not installed.")
        if office.pdf_mode == "nothing":
            return
        path = args[0] if isinstance(args[0], str) else args[1]
        Path(path).write_bytes(fake_pdf(office.pdf_label or self.label, office.pdf_mode))


def fake_pdf(label, mode):
    """A PDF shaped like one Office saves from a labeled document."""
    name = f"MSIP_Label_{label.label_id}_Enabled".encode()
    if mode == "none":
        return PDF_PLAIN
    if mode == "flate":
        xmp = b"<x:xmpmeta><pdfx:" + name + b">true</pdfx:" + name + b"></x:xmpmeta>"
        packed = zlib.compress(xmp)
        return (b"%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Metadata 2 0 R >>\nendobj\n2 0 obj\n<< /Length "
                + str(len(packed)).encode() + b" /Filter /FlateDecode >>\nstream\r\n" + packed
                + b"\r\nendstream\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n")
    encrypt = b" /Encrypt 5 0 R" if mode == "encrypted" else b""
    return (b"%PDF-1.7\n1 0 obj\n<< /Type /Catalog >>\nendobj\n3 0 obj\n<< /" + name + b" (true) >>\nendobj\n"
            b"trailer\n<< /Root 1 0 R /Info 3 0 R" + encrypt + b" >>\n%%EOF\n")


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
        self.output = self.folder / f"Synthetic Résumé_SB{self.suffix}"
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
                                 run_office=self.run_office, maskable=[PUBLIC])
        output = self.folder / f"{self.source.stem}_SB{self.suffix}"
        self.assertEqual(report["output"], str(output))
        self.assertEqual(report["label_after"]["label_id"], INTERNAL.label_id)
        self.assertEqual(report["label_after"]["site_id"], RESTRICTED.site_id)
        self.assertEqual(output.read_bytes(), PLAIN_BYTES)

    def test_public_file_is_skipped_when_target_is_internal(self):
        self.office.default_label = PUBLIC
        with self.assertRaises(relabel.AlreadyMaskable):
            relabel.relabel(self.source, RESTRICTED, INTERNAL, "Approved", staging_dir=self.staging,
                            run_office=self.run_office, maskable=[PUBLIC])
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
        with self.assertRaisesRegex(relabel.RelabelError, "API to change the label of an existing PDF"):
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
        self.assertTrue((self.folder / "Letter_SB.docx").is_file())
        self.assertEqual(results[3]["container"], "pdf-protected")

    def test_expand_paths_from_folders(self):
        (self.folder / "Letter.docx").write_bytes(ENCRYPTED_BYTES)
        (self.folder / "Scan.pdf").write_bytes(PDF_PLAIN)
        (self.folder / "notes.txt").write_text("ignored")
        (self.folder / "~$lock.xlsx").write_bytes(b"")
        (self.folder / "Old_Public.xlsx").write_bytes(PLAIN_BYTES)
        (self.folder / "Older_SB.docx").write_bytes(PLAIN_BYTES)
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

    @unittest.skipUnless(importlib.util.find_spec("openpyxl") and importlib.util.find_spec("docx"),
                         "openpyxl and python-docx (requirements-dev.txt) are not installed")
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
        patcher = patch.object(relabel, "preflight", return_value={"Excel": "16.0"})
        self.preflight = patcher.start()
        self.addCleanup(patcher.stop)
        patcher = patch.object(relabel, "write_report", return_value=self.folder / "r.json")
        self.write_report = patcher.start()
        self.addCleanup(patcher.stop)

    def fake_report(self, source, *args, **kwargs):
        return {"label_after": asdict(PUBLIC), "output_container": "zip",
                "output": str(source.with_name(f"{source.stem}_SB{source.suffix}"))}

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
        self.assertEqual(run.call_args.kwargs["output_suffix"], "_SB")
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


    def test_zip_input_relabels_every_file_inside(self):
        batch = self.folder / "Batch.zip"
        with zipfile.ZipFile(batch, "w") as archive:
            archive.writestr("Book.xlsx", ENCRYPTED_BYTES)
            archive.writestr("Letters/Letter.docx", ENCRYPTED_BYTES)
            archive.writestr("readme.txt", "ignored")
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel", side_effect=self.fake_report) as run:
            code = relabel.main(["relabel", str(batch), "--justification", "Approved"])
        self.assertEqual(code, 0)
        processed = sorted(str(call.args[0].relative_to(self.folder.resolve())).replace("\\", "/")
                           for call in run.call_args_list)
        self.assertEqual(processed, ["Batch/Book.xlsx", "Batch/Letters/Letter.docx"])
        self.assertEqual({call.kwargs["output_suffix"] for call in run.call_args_list}, {"_SB"})

    def test_output_suffix_option(self):
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel", side_effect=self.fake_report) as run:
            code = relabel.main(["relabel", str(self.source), "--justification", "x", "--output-suffix", " SB2 "])
        self.assertEqual(code, 0)
        self.assertEqual(run.call_args.kwargs["output_suffix"], " SB2 ")

    def test_bad_output_suffix_fails_before_any_work(self):
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel", side_effect=self.fake_report) as run:
            code = relabel.main(["relabel", str(self.source), "--justification", "x", "--output-suffix", "a/b"])
        self.assertEqual(code, 1)
        run.assert_not_called()

    def test_run_config_output_suffix(self):
        config = dict(relabel.RUN_CONFIG, mode="relabel", paths=[str(self.source)], justification="Approved",
                      output_suffix="_Done")
        with patch.dict(relabel.RUN_CONFIG, config), \
                patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel", side_effect=self.fake_report) as run:
            self.assertEqual(relabel.main([]), 0)
        self.assertEqual(run.call_args.kwargs["output_suffix"], "_Done")


    def test_pdf_copies_default_and_option(self):
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel_many", return_value=[]) as many:
            relabel.main(["relabel", str(self.source), "--justification", "x"])
            self.assertEqual(many.call_args.kwargs["pdf_copies"], "matching")
            relabel.main(["relabel", str(self.source), "--justification", "x", "--pdf-copies", "all"])
            self.assertEqual(many.call_args.kwargs["pdf_copies"], "all")

    def test_run_config_pdf_copies(self):
        config = dict(relabel.RUN_CONFIG, mode="relabel", paths=[str(self.source)], justification="x",
                      pdf_copies="None ")
        with patch.dict(relabel.RUN_CONFIG, config), \
                patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel_many", return_value=[]) as many:
            self.assertEqual(relabel.main([]), 0)
        self.assertEqual(many.call_args.kwargs["pdf_copies"], "none")
        config["pdf_copies"] = "sometimes"
        with patch.dict(relabel.RUN_CONFIG, config), \
                patch.object(relabel, "relabel_many", return_value=[]) as many:
            self.assertEqual(relabel.main([]), 1)
        many.assert_not_called()

    def test_summary_and_exit_code_with_pdfs(self):
        pdf_ok = {"source": str(self.folder / "R.pdf"), "status": "pdf-done", "pdf_status": "verified",
                  "message": "made R_SB.pdf from R.docx", "container": "pdf-protected"}
        office_ok = {"source": str(self.source), "status": "ok",
                     "report": {"output": "x_SB.xlsx", "output_container": "zip",
                                "pdf": {"status": "unverified", "output": "x_SB.pdf"}}}
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel_many", return_value=[office_ok, pdf_ok]), \
                patch("builtins.print") as printed:
            code = relabel.main(["relabel", str(self.source), "--justification", "x"])
        text = "\n".join(str(c.args[0]) if c.args else "" for c in printed.call_args_list)
        self.assertEqual(code, 0)
        self.assertIn("+ PDF x_SB.pdf (no label found in the PDF's metadata", text)
        self.assertIn("PDF OK  R.pdf: made R_SB.pdf from R.docx (Public label found in the PDF)", text)
        office_ok["report"]["pdf"] = {"status": "failed", "output": None, "message": "PDF not made: boom"}
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel_many", return_value=[office_ok]), patch("builtins.print"):
            self.assertEqual(relabel.main(["relabel", str(self.source), "--justification", "x"]), 2)


    def test_preflight_runs_once_per_needed_app_before_any_file(self):
        word = self.folder / "Letter.docx"
        word.write_bytes(ENCRYPTED_BYTES)
        calls = []
        self.preflight.side_effect = lambda apps, timeout: calls.append([a.name for a in apps]) or {}
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel_many", side_effect=lambda *a, **k: calls.append("batch") or []):
            relabel.main(["relabel", str(self.source), str(word), "--justification", "x"])
        self.assertEqual(calls, [["Excel", "Word"], "batch"])

    def test_preflight_failure_stops_before_any_file(self):
        self.preflight.side_effect = relabel.RelabelError("Checked before processing any file: no labeling")
        with patch.object(relabel, "load_labels", return_value=relabel.LabelSet(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel_many") as many:
            self.assertEqual(relabel.main(["relabel", str(self.source), "--justification", "x"]), 1)
        many.assert_not_called()

    def test_no_preflight_for_pdfs_only(self):
        pdf = self.folder / "Scan.pdf"
        pdf.write_bytes(PDF_PLAIN)
        relabel.main(["relabel", str(pdf)])
        self.preflight.assert_not_called()


class OutputSuffixTests(Base):
    def test_default_output_is_named_sb(self):
        report = self.relabel()
        self.assertEqual(report["output"], str(self.folder / f"{self.source.stem}_SB{self.suffix}"))

    def test_custom_suffix(self):
        report = self.relabel(output_suffix=" - SB")
        self.assertEqual(Path(report["output"]).name, f"{self.source.stem} - SB{self.suffix}")

    def test_suffix_validation(self):
        self.assertEqual(relabel.check_output_suffix(None), "_SB")
        self.assertEqual(relabel.check_output_suffix(" SB"), " SB")
        for bad in ("", "   ", "a/b", "a\\b", "x?", "SB.", "a:b", "tab\t"):
            with self.subTest(bad=bad), self.assertRaises(relabel.RelabelError):
                relabel.check_output_suffix(bad)
        with self.assertRaises(relabel.RelabelError):
            self.relabel(output_suffix="bad|name")
        self.assert_only_source_left()

    def test_earlier_sb_outputs_are_not_picked_up_again(self):
        self.relabel()
        paths, errors = relabel.expand_paths([str(self.folder)])
        self.assertEqual([p.name for p in paths], [self.source.name])
        self.assertEqual(errors, {})


class ZipInputTests(Base):
    def make_zip(self, name, entries):
        path = self.folder / name
        with zipfile.ZipFile(path, "w") as archive:
            for entry, data in entries.items():
                archive.writestr(entry, data)
        return path

    def test_zip_is_extracted_next_to_it_and_all_documents_found(self):
        batch = self.make_zip("Batch.zip", {
            "Book.xlsx": ENCRYPTED_BYTES,
            "Team/Letter.docx": ENCRYPTED_BYTES,
            "Team/Deep/Report.xlsm": ENCRYPTED_BYTES,
            "Team/Scan.pdf": PDF_PLAIN,
            "Team/notes.txt": "ignored",
            "Team/~$Letter.docx": b"lock file",
            "Old_SB.xlsx": PLAIN_BYTES,
            "Legacy.xls": b"old",
            "__MACOSX/._Book.xlsx": b"junk",
            ".DS_Store": b"junk",
        })
        before = batch.read_bytes()
        paths, errors = relabel.expand_paths([str(batch)])
        folder = (self.folder / "Batch").resolve()
        self.assertTrue(folder.is_dir())
        self.assertEqual(sorted(str(p.relative_to(folder)).replace("\\", "/") for p in paths),
                         ["Book.xlsx", "Team/Deep/Report.xlsm", "Team/Letter.docx", "Team/Scan.pdf"])
        self.assertEqual(len(errors), 1)
        self.assertIn("Save it as .xlsx", next(iter(errors.values())))
        self.assertFalse((folder / "__MACOSX").exists())
        self.assertFalse((folder / ".DS_Store").exists())
        self.assertEqual((folder / "Team" / "Letter.docx").read_bytes(), ENCRYPTED_BYTES)
        self.assertEqual(batch.read_bytes(), before)

    def test_second_run_uses_a_new_folder(self):
        batch = self.make_zip("Batch.zip", {"Book.xlsx": ENCRYPTED_BYTES})
        (self.folder / "Batch").mkdir()
        (self.folder / "Batch" / "mine.txt").write_text("keep")
        paths, errors = relabel.expand_paths([str(batch)])
        self.assertEqual(errors, {})
        self.assertEqual(paths, [(self.folder / "Batch (2)" / "Book.xlsx").resolve()])
        self.assertEqual(sorted(p.name for p in (self.folder / "Batch").iterdir()), ["mine.txt"])

    def test_relabel_files_from_zip_publishes_sb_copies(self):
        batch = self.make_zip("Batch.zip", {"Book.xlsx": ENCRYPTED_BYTES, "Docs/Letter.docx": ENCRYPTED_BYTES})
        paths, errors = relabel.expand_paths([str(batch)])
        results = relabel.relabel_many(paths, RESTRICTED, PUBLIC, "Approved", staging_dir=self.staging,
                                       run_office=self.run_office)
        self.assertEqual([r["status"] for r in results], ["ok", "ok"])
        folder = self.folder / "Batch"
        self.assertEqual((folder / "Book_SB.xlsx").read_bytes(), PLAIN_BYTES)
        self.assertEqual((folder / "Docs" / "Letter_SB.docx").read_bytes(), PLAIN_BYTES)
        self.assertEqual((folder / "Book.xlsx").read_bytes(), ENCRYPTED_BYTES)

    def test_only_restricted_files_in_zip_are_changed(self):
        batch = self.make_zip("Batch.zip", {"Restricted.xlsx": ENCRYPTED_BYTES, "Public.docx": PLAIN_BYTES,
                                            "Internal.xlsx": PLAIN_BYTES})
        paths, _ = relabel.expand_paths([str(batch)])
        labels = {"Restricted.xlsx": RESTRICTED, "Public.docx": PUBLIC, "Internal.xlsx": INTERNAL}
        staged = {}
        real_copy = relabel.shutil.copy2

        def copy2(src, dst, *a, **k):
            staged[str(dst)] = Path(src).name
            return real_copy(src, dst, *a, **k)
        self.office.label_for = lambda path: self.office.labels.get(path, labels.get(staged.get(path)))
        with patch.object(relabel.shutil, "copy2", copy2):
            results = relabel.relabel_many(paths, RESTRICTED, PUBLIC, "Approved", staging_dir=self.staging,
                                           run_office=self.run_office, maskable=[INTERNAL])
        self.assertEqual({Path(r["source"]).name: r["status"] for r in results},
                         {"Restricted.xlsx": "ok", "Public.docx": "skipped", "Internal.xlsx": "skipped"})
        self.assertEqual(sorted(p.name for p in (self.folder / "Batch").iterdir()),
                         ["Internal.xlsx", "Public.docx", "Restricted.xlsx", "Restricted_SB.xlsx"])

    def test_nested_zip_is_extracted(self):
        inner = self.folder / "inner.zip"
        with zipfile.ZipFile(inner, "w") as archive:
            archive.writestr("Inner.docx", ENCRYPTED_BYTES)
        batch = self.make_zip("Batch.zip", {"Book.xlsx": ENCRYPTED_BYTES, "More/inner.zip": inner.read_bytes()})
        inner.unlink()
        paths, errors = relabel.expand_paths([str(batch)])
        self.assertEqual(errors, {})
        self.assertEqual(sorted(p.name for p in paths), ["Book.xlsx", "Inner.docx"])
        self.assertTrue((self.folder / "Batch" / "More" / "inner" / "Inner.docx").is_file())

    def test_nesting_limit(self):
        inner = self.folder / "inner.zip"
        with zipfile.ZipFile(inner, "w") as archive:
            archive.writestr("Inner.docx", ENCRYPTED_BYTES)
        batch = self.make_zip("Batch.zip", {"Book.xlsx": ENCRYPTED_BYTES, "inner.zip": inner.read_bytes()})
        inner.unlink()
        with patch.object(relabel, "ZIP_MAX_DEPTH", 0):
            paths, errors = relabel.expand_paths([str(batch)])
        self.assertEqual([p.name for p in paths], ["Book.xlsx"])
        self.assertIn("nested more than 0 levels", " ".join(errors.values()))

    def test_entries_that_would_leave_the_folder_are_not_extracted(self):
        batch = self.make_zip("Evil.zip", {
            "../Escaped.xlsx": ENCRYPTED_BYTES,
            "Sub/../../Escaped2.docx": ENCRYPTED_BYTES,
            "/abs/Rooted.xlsx": ENCRYPTED_BYTES,
            "C:/Windows/Drive.xlsx": ENCRYPTED_BYTES,
            "..\\Back.xlsx": ENCRYPTED_BYTES,
            "Good.xlsx": ENCRYPTED_BYTES,
        })
        folder, problems = relabel.extract_zip(batch)
        self.assertEqual(sorted(str(p.relative_to(folder)) for p in folder.rglob("*") if p.is_file()),
                         ["Good.xlsx"])
        self.assertEqual(len(problems), 5)
        self.assertTrue(all("outside the extraction folder" in m for m in problems.values()))
        self.assertEqual(sorted(p.name for p in self.folder.iterdir()), ["Evil", "Evil.zip", self.source.name])

    def test_password_protected_and_link_entries_are_reported(self):
        link = zipfile.ZipInfo("Link.xlsx")
        link.external_attr = (0o120777 << 16)
        batch = self.make_zip("Batch.zip", {"Locked.xlsx": ENCRYPTED_BYTES, link: "/etc/passwd",
                                            "Open.xlsx": ENCRYPTED_BYTES})
        # Python can't write encrypted entries: set the "encrypted" flag in Locked.xlsx's central directory record.
        data = bytearray(batch.read_bytes())
        record = data.index(b"PK\x01\x02")
        while data[record + 46:record + 46 + len(b"Locked.xlsx")] != b"Locked.xlsx":
            record = data.index(b"PK\x01\x02", record + 4)
        data[record + 8] |= 0x1
        batch.write_bytes(bytes(data))
        with zipfile.ZipFile(batch) as archive:
            self.assertTrue(archive.getinfo("Locked.xlsx").flag_bits & 0x1)
        paths, errors = relabel.expand_paths([str(batch)])
        self.assertEqual([p.name for p in paths], ["Open.xlsx"])
        text = " ".join(errors.values())
        self.assertIn("Locked.xlsx: password-protected", text)
        self.assertIn("Link.xlsx: links are not extracted", text)

    def test_size_limit_removes_the_new_folder(self):
        batch = self.make_zip("Big.zip", {"A.xlsx": b"x" * 5000, "B.xlsx": b"y" * 5000})
        with patch.object(relabel, "ZIP_MAX_BYTES", 6000):
            paths, errors = relabel.expand_paths([str(batch)])
        self.assertEqual(paths, [])
        self.assertIn("when extracted", errors[str(batch)])
        self.assertFalse((self.folder / "Big").exists())

    def test_file_count_limit(self):
        batch = self.make_zip("Many.zip", {f"{i}.xlsx": b"x" for i in range(5)})
        with patch.object(relabel, "ZIP_MAX_FILES", 3):
            with self.assertRaisesRegex(relabel.RelabelError, "more than 3 files"):
                relabel.extract_zip(batch)
        self.assertFalse((self.folder / "Many").exists())

    def test_damaged_zip(self):
        bad = self.folder / "Broken.zip"
        bad.write_bytes(b"PK\x03\x04 not really a zip")
        paths, errors = relabel.expand_paths([str(bad)])
        self.assertEqual(paths, [])
        self.assertIn("not a valid .zip", errors[str(bad)])
        self.assertFalse((self.folder / "Broken").exists())

    def test_missing_zip(self):
        paths, errors = relabel.expand_paths([str(self.folder / "Nope.zip")])
        self.assertEqual(paths, [])
        self.assertIn("File does not exist", errors[str(self.folder / "Nope.zip")])

    def test_zip_without_documents(self):
        batch = self.make_zip("Photos.zip", {"a.png": b"png"})
        paths, errors = relabel.expand_paths([str(batch)])
        self.assertEqual(paths, [])
        self.assertIn("No Excel, Word or PDF files in Photos.zip", errors[str(batch)])

    def test_inspect_accepts_zip(self):
        batch = self.make_zip("Batch.zip", {"Scan.pdf": PDF_PURVIEW})
        self.assertEqual(relabel.main(["inspect", str(batch)]), 0)


class PdfCopyTests(Base):
    """Public PDFs made by Word/Excel from the verified Public copy."""

    def pdf_out(self, stem=None):
        return self.folder / f"{stem or self.source.stem}_SB.pdf"

    def test_excel_saves_verified_copy_as_pdf(self):
        report = self.relabel(pdf_copy=True)
        self.assertEqual(report["pdf"]["status"], "verified")
        self.assertEqual(report["pdf"]["output"], str(self.pdf_out()))
        self.assertEqual(report["pdf"]["label_ids_found"], [PUBLIC.label_id])
        self.assertEqual(report["pdf"]["sha256"], relabel.sha256(self.pdf_out()))
        (label, args), = self.office.exports
        self.assertTrue(label.matches(PUBLIC))                      # Exported only after the label change.
        self.assertEqual(args[0], relabel.XL_TYPE_PDF)
        self.assertTrue(args[3])                                    # IncludeDocProperties
        self.assertEqual(self.output.read_bytes(), PLAIN_BYTES)
        self.assertEqual(self.source.read_bytes(), ENCRYPTED_BYTES)
        self.assertEqual(list(self.staging.iterdir()), [])

    def test_no_pdf_unless_asked(self):
        report = self.relabel()
        self.assertIsNone(report["pdf"])
        self.assertEqual(self.office.exports, [])
        self.assertFalse(self.pdf_out().exists())

    def test_label_in_compressed_metadata_is_found(self):
        self.office.pdf_mode = "flate"
        self.assertEqual(self.relabel(pdf_copy=True)["pdf"]["status"], "verified")

    def test_pdf_without_label_metadata_is_published_with_a_warning(self):
        self.office.pdf_mode = "none"
        pdf = self.relabel(pdf_copy=True)["pdf"]
        self.assertEqual((pdf["status"], pdf["label_ids_found"]), ("unverified", []))
        self.assertTrue(self.pdf_out().is_file())

    def test_pdf_naming_restricted_label_is_not_published(self):
        self.office.pdf_label = RESTRICTED
        report = self.relabel(pdf_copy=True)
        self.assertEqual(report["pdf"]["status"], "failed")
        self.assertIn("still names the Restricted label", report["pdf"]["message"])
        self.assertFalse(self.pdf_out().exists())
        self.assertTrue(self.output.is_file())                     # The Office copy is still fine.
        self.assertEqual(list(self.staging.iterdir()), [])

    def test_pdf_naming_another_label_is_not_published(self):
        self.office.pdf_label = INTERNAL
        report = self.relabel(pdf_copy=True)
        self.assertIn("not the Public label", report["pdf"]["message"])
        self.assertFalse(self.pdf_out().exists())

    def test_encrypted_pdf_is_not_published_unless_allowed(self):
        self.office.pdf_mode = "encrypted"
        report = self.relabel(pdf_copy=True)
        self.assertEqual(report["pdf"]["status"], "failed")
        self.assertIn("Not published", report["pdf"]["message"])
        self.assertFalse(self.pdf_out().exists())

    def test_encrypted_pdf_published_when_allowed(self):
        self.office.pdf_mode = "encrypted"
        report = self.relabel(pdf_copy=True, allow_encrypted_output=True)
        self.assertEqual(report["pdf"]["status"], "encrypted")
        self.assertTrue(self.pdf_out().is_file())

    def test_export_error_keeps_the_office_copy(self):
        self.office.pdf_mode = "error"
        report = self.relabel(pdf_copy=True)
        self.assertEqual(report["pdf"]["status"], "failed")
        self.assertIn("could not save the Public copy as PDF", report["pdf"]["message"])
        self.assertIn("not installed", report["pdf"]["message"])
        self.assertTrue(self.output.is_file())
        self.assertFalse(self.pdf_out().exists())

    def test_export_that_writes_nothing(self):
        self.office.pdf_mode = "nothing"
        report = self.relabel(pdf_copy=True)
        self.assertIn("saved no PDF", report["pdf"]["message"])

    def test_existing_pdf_output_is_never_overwritten(self):
        self.pdf_out().write_bytes(b"keep me")
        report = self.relabel(pdf_copy=True)
        self.assertIn("already exists", report["pdf"]["message"])
        self.assertEqual(self.pdf_out().read_bytes(), b"keep me")
        self.assertEqual(self.office.exports, [])
        self.assertTrue(self.output.is_file())

    def test_no_export_when_the_label_change_is_not_confirmed(self):
        self.office.ignore_set_label = True
        with patch.object(relabel, "LABEL_CONFIRM_SECONDS", 0.3):
            with self.assertRaisesRegex(relabel.RelabelError, "did not confirm the Public label"):
                self.relabel(pdf_copy=True)
        self.assertEqual(self.office.exports, [])
        self.assertFalse(self.pdf_out().exists())
        self.assertEqual(list(self.staging.iterdir()), [])

    def test_pdf_label_ids_helper(self):
        for mode in ("plain", "flate"):
            path = self.folder / f"{mode}.pdf"
            path.write_bytes(fake_pdf(PUBLIC, mode))
            self.assertEqual(relabel.pdf_label_ids(path), {PUBLIC.label_id})
        path = self.folder / "upper.pdf"
        path.write_bytes(fake_pdf(PUBLIC, "plain").replace(PUBLIC.label_id.encode(), PUBLIC.label_id.upper().encode()))
        self.assertEqual(relabel.pdf_label_ids(path), {PUBLIC.label_id})
        path.write_bytes(PDF_PLAIN)
        self.assertEqual(relabel.pdf_label_ids(path), set())

    def test_label_in_a_later_compressed_stream_is_found(self):
        first = zlib.compress(b"BT /F1 12 Tf (page text) Tj ET")
        second = zlib.compress(b"<pdfx:MSIP_Label_" + PUBLIC.label_id.encode() + b"_Enabled>true</pdfx:x>")
        data = (b"%PDF-1.7\n4 0 obj\n<< /Length " + str(len(first)).encode() + b" /Filter /FlateDecode >>\n"
                b"stream\n" + first + b"\nendstream\nendobj\n5 0 obj\n<< /Length " + str(len(second)).encode()
                + b" /Filter /FlateDecode >>\nstream\r\n" + second + b"\r\nendstream\nendobj\n%%EOF\n")
        path = self.folder / "two-streams.pdf"
        path.write_bytes(data)
        self.assertEqual(relabel.pdf_label_ids(path), {PUBLIC.label_id})
        self.assertEqual(len(relabel.PDF_STREAM_PATTERN.findall(data)), 2)

    def test_inspect_shows_label_ids_in_unprotected_pdf(self):
        path = self.folder / "Labeled.pdf"
        path.write_bytes(fake_pdf(PUBLIC, "flate"))
        report = relabel.inspect(path)
        self.assertEqual(report["pdf_label_ids"], [PUBLIC.label_id])
        with patch("builtins.print") as printed:
            relabel._print_inspection(report, relabel.LabelSet(RESTRICTED, PUBLIC))
        text = "\n".join(str(c.args[0]) if c.args else "" for c in printed.call_args_list)
        self.assertIn("Configured: Public", text)


class WordPdfCopyTests(Base):
    suffix = ".docx"

    def test_word_export_arguments(self):
        report = self.relabel(pdf_copy=True)
        self.assertEqual(report["pdf"]["status"], "verified")
        (label, args), = self.office.exports
        self.assertTrue(label.matches(PUBLIC))
        self.assertTrue(args[0].endswith(".pdf"))
        self.assertEqual(args[1], relabel.WD_EXPORT_FORMAT_PDF)
        self.assertFalse(args[2])                                   # OpenAfterExport
        self.assertEqual(args[7], relabel.WD_EXPORT_DOCUMENT_CONTENT)
        self.assertTrue(args[8])                                    # IncludeDocProps
        self.assertTrue(args[9])                                    # KeepIRM
        self.assertTrue((self.folder / f"{self.source.stem}_SB.pdf").is_file())


class PdfPairingTests(Base):
    """Existing PDFs are replaced by PDFs made from their Word/Excel originals."""

    def setUp(self):
        super().setUp()
        self.staged = {}
        real_copy = relabel.shutil.copy2

        def copy2(src, dst, *a, **k):
            self.staged[str(dst)] = Path(src).name
            return real_copy(src, dst, *a, **k)
        patcher = patch.object(relabel.shutil, "copy2", copy2)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.labels_by_name = {}
        self.office.label_for = lambda path: self.office.labels.get(
            path, self.labels_by_name.get(self.staged.get(path), RESTRICTED))

    def make(self, *names, content=ENCRYPTED_BYTES):
        paths = []
        for name in names:
            path = self.folder / name
            path.write_bytes(PDF_PURVIEW if name.lower().endswith(".pdf") else content)
            paths.append(path)
        return paths

    def run_many(self, paths, pdf_copies="matching"):
        return relabel.relabel_many(paths, RESTRICTED, PUBLIC, "Approved", staging_dir=self.staging,
                                    run_office=self.run_office, maskable=[INTERNAL], pdf_copies=pdf_copies)

    def by_name(self, results):
        return {Path(r["source"]).name: r for r in results}

    def test_matching_pdf_is_made_from_its_original(self):
        paths = self.make("Report.docx", "Report.pdf", "Book.xlsx")
        results = self.by_name(self.run_many(paths))
        self.assertEqual(results["Report.docx"]["status"], "ok")
        self.assertEqual(results["Report.docx"]["report"]["pdf"]["status"], "verified")
        self.assertEqual(results["Report.pdf"]["status"], "pdf-done")
        self.assertIn("made Report_SB.pdf from Report.docx", results["Report.pdf"]["message"])
        self.assertIsNone(results["Book.xlsx"]["report"]["pdf"])  # No PDF next to it.
        self.assertEqual(len(self.office.exports), 1)
        self.assertTrue((self.folder / "Report_SB.pdf").is_file())
        self.assertEqual((self.folder / "Report.pdf").read_bytes(), PDF_PURVIEW)  # Original PDF untouched.

    def test_pairing_ignores_case(self):
        paths = self.make("report.DOCX", "REPORT.pdf")
        results = self.by_name(self.run_many(paths))
        self.assertEqual(results["REPORT.pdf"]["status"], "pdf-done")

    def test_all_makes_a_pdf_for_every_relabeled_file(self):
        paths = self.make("Report.docx", "Book.xlsx")
        results = self.run_many(paths, "all")
        self.assertEqual([r["report"]["pdf"]["status"] for r in results], ["verified", "verified"])
        self.assertTrue((self.folder / "Book_SB.pdf").is_file())

    def test_none_makes_no_pdfs(self):
        paths = self.make("Report.docx", "Report.pdf")
        results = self.by_name(self.run_many(paths, "none"))
        self.assertEqual(results["Report.pdf"]["status"], "manual")
        self.assertIn("PDF copies are off", results["Report.pdf"]["message"])
        self.assertEqual(self.office.exports, [])

    def test_pdf_without_original_is_manual(self):
        paths = self.make("Scan.pdf", "Other.docx")
        results = self.by_name(self.run_many(paths))
        self.assertEqual(results["Scan.pdf"]["status"], "manual")
        self.assertIn("no Word or Excel file named Scan", results["Scan.pdf"]["message"])
        self.assertEqual(self.office.exports, [])

    def test_two_possible_originals_are_not_guessed(self):
        paths = self.make("Report.docx", "Report.xlsx", "Report.pdf")
        results = self.by_name(self.run_many(paths))
        self.assertEqual(results["Report.pdf"]["status"], "manual")
        self.assertIn("are both next to it", results["Report.pdf"]["message"])
        self.assertEqual(self.office.exports, [])

    def test_original_already_public_is_explained(self):
        self.labels_by_name["Report.docx"] = PUBLIC
        paths = self.make("Report.docx", "Report.pdf")
        results = self.by_name(self.run_many(paths))
        self.assertEqual(results["Report.docx"]["status"], "skipped")
        self.assertEqual(results["Report.pdf"]["status"], "manual")
        self.assertIn("was skipped", results["Report.pdf"]["message"])

    def test_original_failed_is_explained(self):
        self.labels_by_name["Report.docx"] = relabel.Label("Other", "eeeeeeee-eeee-4eee-eeee-eeeeeeeeeeee",
                                                             RESTRICTED.site_id)
        paths = self.make("Report.docx", "Report.pdf")
        results = self.by_name(self.run_many(paths))
        self.assertEqual(results["Report.docx"]["status"], "failed")
        self.assertIn("failed, so no new PDF", results["Report.pdf"]["message"])

    def test_pdf_not_made_is_explained(self):
        self.office.pdf_mode = "error"
        paths = self.make("Report.docx", "Report.pdf")
        results = self.by_name(self.run_many(paths))
        self.assertEqual(results["Report.docx"]["status"], "ok")
        self.assertEqual(results["Report.pdf"]["status"], "manual")
        self.assertIn("its PDF was not made", results["Report.pdf"]["message"])

    def test_results_keep_input_order(self):
        paths = self.make("A.pdf", "A.docx", "B.xlsx")
        self.assertEqual([Path(r["source"]).name for r in self.run_many(paths)], ["A.pdf", "A.docx", "B.xlsx"])

    def test_bad_pdf_copies_value(self):
        with self.assertRaisesRegex(relabel.RelabelError, "pdf_copies must be one of"):
            self.run_many(self.make("A.docx"), "sometimes")

    def test_zip_with_word_file_and_its_pdf(self):
        batch = self.folder / "Batch.zip"
        with zipfile.ZipFile(batch, "w") as archive:
            archive.writestr("Q4/Report.docx", ENCRYPTED_BYTES)
            archive.writestr("Q4/Report.pdf", PDF_PURVIEW)
            archive.writestr("Q4/Scan.pdf", PDF_PURVIEW)
        paths, errors = relabel.expand_paths([str(batch)])
        self.assertEqual(errors, {})
        results = self.by_name(self.run_many(paths))
        self.assertEqual({k: v["status"] for k, v in results.items()},
                         {"Report.docx": "ok", "Report.pdf": "pdf-done", "Scan.pdf": "manual"})
        q4 = self.folder / "Batch" / "Q4"
        self.assertEqual(sorted(p.name for p in q4.iterdir()),
                         ["Report.docx", "Report.pdf", "Report_SB.docx", "Report_SB.pdf", "Scan.pdf"])


class PreflightTests(Base):
    def test_checks_labeling_on_a_blank_file_without_saving(self):
        versions = relabel.preflight([relabel.EXCEL, relabel.WORD], run_office=self.run_office)
        self.assertEqual(set(versions), {"Excel", "Word"})
        self.assertEqual(self.office.started, ["Excel.Application", "Word.Application"])
        self.assertEqual(len(self.office.quit_calls), 2)
        self.assertEqual(sorted(p.name for p in self.folder.iterdir()), [self.source.name])

    def test_missing_sensitivity_label_api(self):
        class NoLabelDocument:
            @property
            def SensitivityLabel(self):
                raise FakeComError(0x80020006, "Unknown name.")

            def Close(self, *args):
                pass

        def run_office(task, office_app, timeout):
            app = SimpleNamespace(Version="15.0", Workbooks=SimpleNamespace(Add=NoLabelDocument),
                                  Documents=SimpleNamespace(Add=NoLabelDocument))
            return task(app, SimpleNamespace(missing=None))
        with self.assertRaisesRegex(relabel.RelabelError, "Checked before processing any file: Excel"):
            relabel.preflight([relabel.EXCEL], run_office=run_office)

    def test_pywin32_missing_is_reported_once(self):
        def backend_factory():
            raise relabel.RelabelError("pywin32 is not installed for this Python interpreter")
        run_office = functools.partial(relabel.run_in_office, backend_factory=backend_factory)
        with self.assertRaisesRegex(relabel.RelabelError, "Checked before processing any file.*pywin32"):
            relabel.preflight([relabel.WORD], run_office=run_office)


if __name__ == "__main__":
    unittest.main()
