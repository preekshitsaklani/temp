"""Tests that run anywhere (no Windows or Excel). Fake COM objects mirror the Office object model."""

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
import relabel  # noqa: E402

RESTRICTED = relabel.Label("AMEX Restricted", "aaaaaaaa-aaaa-4aaa-aaaa-aaaaaaaaaaaa",
                           "cccccccc-cccc-4ccc-cccc-cccccccccccc")
PUBLIC = relabel.Label("AMEX Public", "bbbbbbbb-bbbb-4bbb-bbbb-bbbbbbbbbbbb", RESTRICTED.site_id)
ENCRYPTED_BYTES = relabel.OLE_MAGIC + b"synthetic encrypted restricted workbook"
PLAIN_BYTES = relabel.ZIP_MAGIC + b"synthetic unencrypted workbook"


class FakeComError(Exception):
    """Shaped like pywintypes.com_error."""

    def __init__(self, hresult, description, scode=None):
        super().__init__(hresult, "Exception occurred.", (0, "Microsoft Excel", description, None, 0, scode), None)
        self.hresult = hresult
        self.strerror = "Exception occurred."
        self.excepinfo = (0, "Microsoft Excel", description, None, 0, scode)
        self.argerror = None


class FakeOffice:
    """Shared state: the labels Excel 'sees' per file, and policy behavior."""

    def __init__(self):
        self.labels = {}                 # path -> Label | None
        self.default_label = RESTRICTED
        self.policy_denies = False
        self.ignore_set_label = False
        self.public_stays_encrypted = False
        self.hang_on_open = False
        self.preexisting_workbooks = 0
        self.released = threading.Event()
        self.quit_calls = 0
        self.terminated = []
        self.on_open = None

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
    def __init__(self, book):
        self.book = book

    def GetLabel(self):
        return FakeLabelInfo(self.book.label)

    def CreateLabelInfo(self):
        return FakeLabelInfo()

    def SetLabel(self, info, context):
        office = self.book.office
        if office.policy_denies:
            raise FakeComError(0x80020009, "The label change is blocked by policy.", 0x80070005)
        assert info.AssignmentMethod == relabel.MSO_ASSIGNMENT_METHOD_PRIVILEGED
        assert info.Justification
        office.last_justification = info.Justification
        if not office.ignore_set_label:
            self.book.label = relabel.Label(info.LabelName, info.LabelId, info.SiteId)
            self.book.Saved = False


class FakeBook:
    def __init__(self, office, path, read_only):
        self.office, self.path, self.ReadOnly = office, path, read_only
        self.label = office.label_for(path)
        self.Saved = True
        self.SensitivityLabel = FakeSensitivityLabel(self)
        self.closed = False

    def Save(self):
        assert not self.ReadOnly
        self.office.labels[self.path] = self.label
        public = self.label is not None and self.label.matches(PUBLIC)
        encrypted = not public or self.office.public_stays_encrypted
        Path(self.path).write_bytes(ENCRYPTED_BYTES if encrypted else PLAIN_BYTES)
        self.Saved = True

    def Close(self, save_changes):
        assert save_changes is False
        self.closed = True


class FakeWorkbooks:
    def __init__(self, office):
        self.office = office
        self.open_books = [object()] * office.preexisting_workbooks

    @property
    def Count(self):
        return len(self.open_books)

    def __call__(self, index):
        return self.open_books[index - 1]

    def Open(self, path, *args):
        if self.office.hang_on_open:
            self.office.released.wait(10)
            raise FakeComError(0x800706BA, "The RPC server is unavailable.")
        if self.office.on_open:
            self.office.on_open(path, args)
        book = FakeBook(self.office, path, args[1])
        self.open_books.append(book)
        return book

    def Add(self):
        book = FakeBook(self.office, "Book1", False)
        self.open_books.append(book)
        return book


class FakeExcel:
    def __init__(self, office):
        self.office = office
        self.Workbooks = FakeWorkbooks(office)
        self.Visible = office.preexisting_workbooks > 0
        self.Hwnd = 1

    def Quit(self):
        self.office.quit_calls += 1


class FakeBackend:
    missing = None

    def __init__(self, office):
        self.office = office
        self.initialized = 0
        self.uninitialized = 0

    def initialize(self):
        self.initialized += 1

    def uninitialize(self):
        self.uninitialized += 1

    def start_excel(self):
        return FakeExcel(self.office)

    def process_id(self, excel):
        return 4242

    def pump(self):
        pass

    def terminate(self, pid):
        self.office.terminated.append(pid)
        self.office.released.set()

    def wait_for_exit(self, pid, seconds):
        return True


class Base(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.staging = self.folder / "staging"
        self.source = self.folder / "Synthetic Résumé.xlsx"
        self.source.write_bytes(ENCRYPTED_BYTES)
        self.output = self.folder / "Synthetic Résumé_Public.xlsx"
        self.office = FakeOffice()
        self.backend = FakeBackend(self.office)
        self.run_excel = functools.partial(relabel.run_in_excel, backend_factory=lambda: self.backend)
        logging.disable(logging.CRITICAL)
        self.addCleanup(logging.disable, logging.NOTSET)

    def relabel(self, **kwargs):
        options = dict(staging_dir=self.staging, run_excel=self.run_excel)
        options.update(kwargs)
        return relabel.relabel(self.source, RESTRICTED, PUBLIC, "  Approved synthetic test  ", **options)

    def assert_only_source_left(self):
        self.assertEqual(sorted(p.name for p in self.folder.iterdir() if p.is_file()), [self.source.name])
        self.assertEqual(list(self.staging.iterdir()) if self.staging.exists() else [], [])
        self.assertEqual(self.source.read_bytes(), ENCRYPTED_BYTES)


class RelabelFlowTests(Base):
    def test_success_publishes_verified_unencrypted_copy_and_keeps_source(self):
        report = self.relabel()
        self.assertEqual(report["output"], str(self.output))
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
        self.assertEqual(self.office.quit_calls, 1)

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
        with self.assertRaisesRegex(relabel.RelabelError, "already has the Public label"):
            self.relabel()
        self.assert_only_source_left()

    def test_unlabeled_workbook(self):
        self.office.default_label = None
        with self.assertRaisesRegex(relabel.RelabelError, "no sensitivity label"):
            self.relabel()
        self.assert_only_source_left()

    def test_policy_rejection_reports_codes(self):
        self.office.policy_denies = True
        with self.assertRaises(relabel.ExcelError) as caught:
            self.relabel()
        message = str(caught.exception)
        self.assertIn("did not accept the Public label", message)
        self.assertIn("scode=0x80070005", message)
        self.assertIn("Access denied", message)
        self.assert_only_source_left()
        self.assertEqual(self.office.quit_calls, 1)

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
        with self.assertLogs("relabel", level="WARNING") as logs:
            logging.disable(logging.NOTSET)
            self.relabel()
        self.assertTrue(any("Only the IDs are enforced" in line for line in logs.output))
        self.assertTrue(self.output.is_file())

    def test_existing_output_stops_before_excel_runs(self):
        self.output.write_bytes(b"existing")
        with self.assertRaisesRegex(relabel.RelabelError, "already exists"):
            self.relabel(run_excel=lambda *a: self.fail("Excel should not run"))
        self.assertEqual(self.output.read_bytes(), b"existing")

    def test_output_created_concurrently_is_not_overwritten(self):
        def on_open(path, args):
            if args[1]:  # The verification reopen happens just before publishing.
                self.output.write_bytes(b"concurrent")
        self.office.on_open = on_open
        with self.assertRaisesRegex(relabel.RelabelError, "already exists"):
            self.relabel()
        self.assertEqual(self.output.read_bytes(), b"concurrent")

    def test_empty_justification_stops_before_excel_runs(self):
        with self.assertRaisesRegex(relabel.RelabelError, "justification"):
            relabel.relabel(self.source, RESTRICTED, PUBLIC, "  ", staging_dir=self.staging,
                            run_excel=lambda *a: self.fail("Excel should not run"))

    def test_changed_source_is_reported(self):
        def on_open(path, args):
            self.source.write_bytes(ENCRYPTED_BYTES + b"changed")
        self.office.on_open = on_open
        with self.assertRaisesRegex(relabel.RelabelError, "source workbook changed"):
            self.relabel()


class ExcelRunnerTests(Base):
    def test_timeout_stops_only_the_dedicated_excel(self):
        self.office.hang_on_open = True
        with patch.object(relabel, "TERMINATE_JOIN_SECONDS", 5):
            with self.assertRaisesRegex(relabel.RelabelError, "did not finish within 0.2 seconds"):
                relabel.run_in_excel(relabel.inspect_task(str(self.source)), 0.2,
                                     backend_factory=lambda: self.backend)
        self.assertEqual(self.office.terminated, [4242])

    def test_excel_already_in_use_is_never_closed_or_killed(self):
        self.office.preexisting_workbooks = 1
        with self.assertRaisesRegex(relabel.RelabelError, "already in use"):
            relabel.run_in_excel(relabel.inspect_task(str(self.source)), 5, backend_factory=lambda: self.backend)
        self.assertEqual(self.office.quit_calls, 0)
        self.assertEqual(self.office.terminated, [])
        self.assertEqual(self.backend.uninitialized, 1)

    def test_unexpected_error_keeps_type_and_codes(self):
        def task(excel, backend):
            raise FakeComError(0x80020006, None)
        with self.assertRaises(relabel.ExcelError) as caught:
            relabel.run_in_excel(task, 5, backend_factory=lambda: self.backend)
        self.assertIn("hresult=0x80020006", str(caught.exception))
        self.assertIn("built-in sensitivity labeling", str(caught.exception))
        self.assertEqual(self.office.quit_calls, 1)

    def test_win32_error_description(self):
        error = SimpleNamespace(winerror=5, funcname="CreateJobObject", strerror="Access is denied.")
        text = relabel.describe_exception(error)
        self.assertIn("winerror=5", text)
        self.assertIn("CreateJobObject", text)
        self.assertIn("endpoint-security", text)

    def test_inspect_reports_label_and_encryption(self):
        report = relabel.inspect(self.source, run_excel=self.run_excel)
        self.assertEqual(report["label"], asdict(RESTRICTED))
        self.assertEqual(report["container"], "ole")

    def test_inspect_unlabeled_workbook(self):
        self.office.default_label = None
        self.assertIsNone(relabel.inspect(self.source, run_excel=self.run_excel)["label"])


class HelperTests(Base):
    def test_bad_extension(self):
        path = self.folder / "legacy.xls"
        path.touch()
        with self.assertRaisesRegex(relabel.RelabelError, "Enter an Excel file"):
            relabel.workbook_path(str(path))

    def test_missing_file(self):
        with self.assertRaisesRegex(relabel.RelabelError, "does not exist"):
            relabel.workbook_path(str(self.folder / "missing.xlsx"))

    def test_excel_lock_file(self):
        path = self.folder / "~$example.xlsx"
        path.touch()
        with self.assertRaises(relabel.RelabelError):
            relabel.workbook_path(str(path))

    def test_quoted_unicode_path(self):
        self.assertEqual(relabel.workbook_path(f' "{self.source}" '), self.source.resolve())

    def test_braced_guids_from_excel_are_accepted(self):
        info = SimpleNamespace(LabelName="", LabelId="{" + RESTRICTED.label_id.upper() + "}",
                               SiteId=RESTRICTED.site_id)
        book = SimpleNamespace(SensitivityLabel=SimpleNamespace(GetLabel=lambda: info))
        self.assertTrue(relabel.read_label(book, "label").matches(RESTRICTED))

    def test_invalid_identifier_reported(self):
        info = SimpleNamespace(LabelName="x", LabelId=RESTRICTED.label_id, SiteId="not-a-guid")
        book = SimpleNamespace(SensitivityLabel=SimpleNamespace(GetLabel=lambda: info))
        with self.assertRaisesRegex(relabel.RelabelError, "invalid SiteId"):
            relabel.read_label(book, "label")

    def test_file_container(self):
        self.assertEqual(relabel.file_container(self.source), "ole")
        plain = self.folder / "plain.xlsx"
        plain.write_bytes(PLAIN_BYTES)
        self.assertEqual(relabel.file_container(plain), "zip")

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

    def test_missing_profile(self):
        with self.assertRaisesRegex(relabel.RelabelError, "Label configuration file is missing"):
            relabel.load_profile(self.folder / "labels.json")

    def test_example_profile_needs_real_guids(self):
        with self.assertRaisesRegex(relabel.RelabelError, "invalid LabelId"):
            relabel.load_profile(relabel.HERE / "labels.example.json")

    def test_report_contains_no_cell_content(self):
        report = self.relabel()
        path = relabel.write_report(report, self.folder / "reports")
        self.assertEqual(json.loads(path.read_text(encoding="utf-8"))["output_sha256"], report["output_sha256"])


class MainTests(Base):
    def setUp(self):
        super().setUp()
        patcher = patch.object(relabel, "setup_logging", return_value=self.folder)
        patcher.start()
        self.addCleanup(patcher.stop)
        patcher = patch.object(relabel, "require_windows")
        patcher.start()
        self.addCleanup(patcher.stop)

    def test_legacy_inspect_flag(self):
        with patch.object(relabel, "inspect", return_value={"label": None, "container": "ole"}) as run:
            self.assertEqual(relabel.main(["--inspect", str(self.source)]), 0)
        run.assert_called_once()

    def test_relabel_command(self):
        report = {"label_after": asdict(PUBLIC), "output_container": "zip", "output": str(self.output)}
        with patch.object(relabel, "load_profile", return_value=(RESTRICTED, PUBLIC)), \
                patch.object(relabel, "relabel", return_value=report) as run, \
                patch.object(relabel, "write_report", return_value=self.folder / "r.json"):
            code = relabel.main(["relabel", str(self.source), "--justification", "Approved"])
        self.assertEqual(code, 0)
        self.assertEqual(run.call_args.args[3], "Approved")

    def test_run_config_used_without_arguments(self):
        config = dict(relabel.RUN_CONFIG, mode="inspect", path=str(self.source))
        with patch.dict(relabel.RUN_CONFIG, config), \
                patch.object(relabel, "inspect", return_value={"label": asdict(RESTRICTED), "container": "ole"}):
            self.assertEqual(relabel.main([]), 0)

    def test_failure_returns_1(self):
        with patch.object(relabel, "load_profile", side_effect=relabel.RelabelError("bad config")):
            self.assertEqual(relabel.main(["relabel", str(self.source), "--justification", "x"]), 1)


if __name__ == "__main__":
    unittest.main()
