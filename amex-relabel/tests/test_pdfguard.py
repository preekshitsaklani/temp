"""Tests for pdfguard and pdf_doctor, on synthetic files only (fictional PII, no real documents).

The "Purview" sample here is a look-alike built for testing: a normal PDF with the marker names and an
embedded payload of random bytes. It exercises the detection logic but is NOT a real protected file.
"""

import io
import json
import os
import re
import sys
import tempfile
import unittest
from contextlib import redirect_stdout

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from pdfguard import detect, integrity, redact          # noqa: E402
from pdfguard.audit import AuditLog                     # noqa: E402
import pdf_doctor                                       # noqa: E402

try:
    import pymupdf
except ImportError:
    pymupdf = None

needs_pymupdf = unittest.skipIf(pymupdf is None, "PyMuPDF not installed")

FAKE_LINES = ["Customer: Jane Testperson", "Email: jane.testperson@example.com",
              "Phone: 555-0142", "SSN: 900-12-3456", "Account note: quarterly review"]
SSN = re.compile(r"\b9\d\d-\d\d-\d{4}\b")
EMAIL = re.compile(r"\b[\w.]+@example\.com\b")


def fake_detector(text):
    """Test-only detector (stands in for the user's own masker)."""
    return [m.group(0) for m in SSN.finditer(text)] + [m.span() for m in EMAIL.finditer(text)]


def build_pdf(path, lines=FAKE_LINES, pages=2, **save):
    doc = pymupdf.open()
    for number in range(pages):
        page = doc.new_page()
        for i, line in enumerate(lines):
            page.insert_text((72, 72 + 18 * i), f"{line} (p{number + 1})" if i == len(lines) - 1 else line)
    doc.set_metadata({"author": "Jane Testperson", "title": "Synthetic"})
    doc.save(path, **save)
    doc.close()
    return path


def build_purview_lookalike(path, payload=b"\x8a" * 4096):
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "This document is protected. Open it with a compatible reader.")
    doc.embfile_add("encrypted-payload.pdf", payload)
    doc.set_metadata({"subject": "/EncryptedPayload MicrosoftIRMServices"})   # marker names only
    doc.save(path)
    doc.close()
    return path


class Tmp(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = self._tmp.name

    def tearDown(self):
        for root, _, files in os.walk(self.dir):
            for name in files:
                os.chmod(os.path.join(root, name), 0o600)
        self._tmp.cleanup()

    def path(self, name):
        return os.path.join(self.dir, name)

    def write(self, name, data):
        with open(self.path(name), "wb") as handle:
            handle.write(data)
        return self.path(name)


class ByteLevelDetectionTests(Tmp):
    """These work without PyMuPDF."""

    def test_missing(self):
        self.assertEqual(detect.diagnose(self.path("nope.pdf")).status, "MISSING")

    def test_empty(self):
        self.assertEqual(detect.diagnose(self.write("e.pdf", b"")).status, "EMPTY")

    def test_zero_filled(self):
        f = detect.diagnose(self.write("z.pdf", b"\0" * 200000))
        self.assertEqual((f.status, f.category), ("ZEROED", "damaged"))

    def test_html_saved_as_pdf(self):
        f = detect.diagnose(self.write("h.pdf", b"<!DOCTYPE html><html><body>Sign in</body></html>"))
        self.assertEqual(f.status, "NOT_PDF")
        self.assertIn("HTML", f.evidence[0])

    def test_ole_saved_as_pdf(self):
        f = detect.diagnose(self.write("o.pdf", detect.OLE_MAGIC + b"\0" * 600))
        self.assertEqual(f.status, "NOT_PDF")
        self.assertIn("OLE", f.evidence[0])

    def test_truncated_without_eof(self):
        f = detect.diagnose(self.write("t.pdf", b"%PDF-1.7\n1 0 obj\n<< /Type /Catalog >>\nendobj\n"))
        self.assertEqual(f.status, "TRUNCATED")

    def test_startxref_past_end(self):
        f = detect.diagnose(self.write("x.pdf", b"%PDF-1.7\nhello\nstartxref\n999999\n%%EOF\n"))
        self.assertEqual(f.status, "TRUNCATED")
        self.assertTrue(any("past the end" in e for e in f.evidence))

    def test_categories_cover_every_status(self):
        for status, (category, meaning, advice) in detect.STATUSES.items():
            self.assertIn(category, ("ok", "damaged", "access", "wrong-content"), status)
            self.assertTrue(meaning and advice)

    def test_cloud_only_not_read(self):
        path = self.write("c.pdf", b"%PDF-1.7\n")
        original = detect.file_attributes
        detect.file_attributes = lambda p: detect.FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS
        try:
            f = detect.diagnose(path)
        finally:
            detect.file_attributes = original
        self.assertEqual((f.status, f.sha256), ("CLOUD_ONLY", None))

    def test_sharing_violation_is_access_not_corruption(self):
        path = self.write("l.pdf", b"%PDF-1.7\n")
        error = PermissionError(13, "The process cannot access the file")
        error.winerror = 32
        real_open = open

        def locked_open(p, mode="r", *a, **k):
            if p == path:
                raise error
            return real_open(p, mode, *a, **k)
        import builtins
        builtins.open = locked_open
        try:
            f = detect.diagnose(path)
        finally:
            builtins.open = real_open
        self.assertEqual((f.status, f.category), ("LOCKED", "access"))


@needs_pymupdf
class StructuralDetectionTests(Tmp):
    def test_good_pdf(self):
        f = detect.diagnose(build_pdf(self.path("ok.pdf")))
        self.assertEqual((f.status, f.pages), ("OK", 2))
        self.assertEqual(len(f.sha256), 64)

    def test_password_protected(self):
        path = build_pdf(self.path("pw.pdf"), encryption=pymupdf.PDF_ENCRYPT_AES_256,
                         user_pw="synthetic", owner_pw="owner-synthetic")
        f = detect.diagnose(path)
        self.assertEqual((f.status, f.category), ("PASSWORD_PROTECTED", "access"))

    def test_permissions_only_encryption(self):
        path = build_pdf(self.path("perm.pdf"), encryption=pymupdf.PDF_ENCRYPT_AES_256,
                         owner_pw="owner-synthetic", permissions=pymupdf.PDF_PERM_PRINT)
        f = detect.diagnose(path)
        self.assertEqual((f.status, f.category), ("PERMISSIONS_RESTRICTED", "ok"))

    def test_purview_lookalike_intact(self):
        f = detect.diagnose(build_purview_lookalike(self.path("p.pdf")))
        self.assertEqual((f.status, f.category), ("PURVIEW_PROTECTED", "access"))
        self.assertTrue(any("not decrypted" in e for e in f.evidence))

    def test_purview_lookalike_truncated_is_damage(self):
        path = build_purview_lookalike(self.path("p.pdf"))
        with open(path, "rb") as handle:
            data = handle.read()
        f = detect.diagnose(self.write("cut.pdf", data[:-120]))
        self.assertEqual((f.status, f.category), ("PURVIEW_PAYLOAD_DAMAGED", "damaged"))

    def test_broken_xref_is_reported_as_repaired(self):
        with open(build_pdf(self.path("ok.pdf")), "rb") as handle:
            data = handle.read()
        damaged = re.sub(rb"xref\r?\n0 \d+", b"xref\n0 999", data, count=1)
        damaged = damaged.replace(b"startxref", b"startxref\n0\n%%EOF\nstartxref") if damaged == data else damaged
        f = detect.diagnose(self.write("bad.pdf", damaged))
        self.assertIn(f.status, ("OK_REPAIRED", "MALFORMED"))
        self.assertEqual(f.category, "damaged")

    def test_garbage_after_header_is_malformed(self):
        f = detect.diagnose(self.write("m.pdf", b"%PDF-1.7\n" + os.urandom(3000) + b"\nstartxref\n10\n%%EOF\n"))
        self.assertIn(f.status, ("MALFORMED", "OK_REPAIRED"))
        self.assertEqual(f.category, "damaged")

    def test_repeated_open_never_changes_bytes(self):
        path = build_pdf(self.path("ok.pdf"))
        before = integrity.sha256_file(path), os.stat(path).st_mtime_ns
        outcome = detect.repeated_open(path, times=6)
        self.assertTrue(outcome["bytes_stable"] and outcome["status_stable"])
        self.assertEqual((integrity.sha256_file(path), os.stat(path).st_mtime_ns), before)

    def test_repeated_open_on_protected_file_is_read_only(self):
        path = build_purview_lookalike(self.path("p.pdf"))
        before = integrity.sha256_file(path)
        outcome = detect.repeated_open(path, times=4)
        self.assertEqual({p["status"] for p in outcome["passes"]}, {"PURVIEW_PROTECTED"})
        self.assertEqual(integrity.sha256_file(path), before)


try:
    import pypdf
except ImportError:
    pypdf = None
import importlib.util
HAVE_CRYPTO = importlib.util.find_spec("cryptography") is not None   # pypdf needs it for AES files


@unittest.skipIf(pypdf is None, "pypdf not installed")
class PypdfStructuralTests(StructuralDetectionTests):
    """Same structural tests, with pypdf as the parser (for machines where PyMuPDF can't be installed)."""

    def setUp(self):
        super().setUp()
        self._backend, detect.BACKEND = detect.BACKEND, "pypdf"

    def tearDown(self):
        detect.BACKEND = self._backend
        super().tearDown()

    def test_backend_is_pypdf(self):
        self.assertEqual(detect.backend(), "pypdf")
        self.assertIn("parsed with pypdf", detect.diagnose(build_pdf(self.path("ok.pdf"))).evidence)

    def test_permissions_only_encryption(self):
        path = build_pdf(self.path("perm.pdf"), encryption=pymupdf.PDF_ENCRYPT_AES_256,
                         owner_pw="owner-synthetic", permissions=pymupdf.PDF_PERM_PRINT)
        f = detect.diagnose(path)
        if HAVE_CRYPTO:
            self.assertEqual(f.status, "PERMISSIONS_RESTRICTED")
        else:                                # can't test AES without 'cryptography': reported, not guessed
            self.assertEqual(f.status, "PASSWORD_PROTECTED")
            self.assertTrue(any("cannot test" in e for e in f.evidence))


@needs_pymupdf
class ByteOnlyFallbackTests(Tmp):
    """With no parser at all, the byte checks still separate damage from protection."""

    def setUp(self):
        super().setUp()
        self._backend, detect.BACKEND = detect.BACKEND, "bytes"

    def tearDown(self):
        detect.BACKEND = self._backend
        super().tearDown()

    def test_statuses(self):
        self.assertEqual(detect.diagnose(build_pdf(self.path("ok.pdf"))).status, "OK")
        self.assertEqual(detect.diagnose(build_purview_lookalike(self.path("p.pdf"))).status, "PURVIEW_PROTECTED")
        self.assertEqual(detect.diagnose(self.write("e.pdf", b"")).status, "EMPTY")

    def test_redaction_explains_what_is_missing(self):
        original, redact.pymupdf = redact.pymupdf, None
        try:
            with self.assertRaises(redact.RedactionError) as ctx:
                redact.redact_pdf(build_pdf(self.path("in.pdf")), self.path("out.pdf"), fake_detector)
        finally:
            redact.pymupdf = original
        self.assertIn("pypdf cannot permanently remove", str(ctx.exception))


@needs_pymupdf
class IntegrityTests(Tmp):
    def test_baseline_then_unchanged(self):
        path = build_pdf(self.path("a.pdf"))
        manifest = self.path("m.json")
        self.assertEqual(integrity.record_baseline([path], manifest)[0]["baseline"], "recorded")
        self.assertEqual(integrity.verify_baseline(manifest)[0]["verdict"], "UNCHANGED")

    def test_change_detected(self):
        path = build_pdf(self.path("a.pdf"))
        manifest = self.path("m.json")
        integrity.record_baseline([path], manifest)
        with open(path, "r+b") as handle:
            handle.seek(0, 2)
            size = handle.tell()
            handle.truncate(size - 50)
        result = integrity.verify_baseline(manifest)[0]
        self.assertEqual((result["verdict"], result["status"]), ("CHANGED", "TRUNCATED"))

    def test_damaged_file_not_recorded_as_baseline(self):
        path = self.write("z.pdf", b"\0" * 1000)
        result = integrity.record_baseline([path], self.path("m.json"))[0]
        self.assertTrue(result["baseline"].startswith("not recorded"))

    def test_backup_verified_read_only_and_reused(self):
        path = build_purview_lookalike(self.path("p.pdf"))
        first = integrity.backup(path, self.path("vault"))
        self.assertEqual(first["result"], "backed up and verified")
        self.assertEqual(integrity.sha256_file(first["backup"]), integrity.sha256_file(path))
        self.assertFalse(os.access(first["backup"], os.W_OK) and os.geteuid() != 0)
        self.assertEqual(integrity.backup(path, self.path("vault"))["result"], "already backed up")

    def test_publish_never_overwrites(self):
        src = self.write("s.bin", b"new")
        dest = self.write("d.bin", b"existing")
        with self.assertRaises(RuntimeError):
            integrity.publish(src, dest)
        with open(dest, "rb") as handle:
            self.assertEqual(handle.read(), b"existing")

    def test_restore_to_new_location(self):
        path = build_pdf(self.path("a.pdf"))
        b = integrity.backup(path, self.path("vault"))
        restored = integrity.restore(b["backup"], self.path("restored.pdf"))
        self.assertEqual(restored["sha256"], integrity.sha256_file(path))

    def test_readiness(self):
        good = build_pdf(self.path("good.pdf"))
        bad = self.write("bad.pdf", b"")
        manifest, vault = self.path("m.json"), self.path("vault")
        integrity.record_baseline([good], manifest)
        integrity.backup(good, vault)
        report = {os.path.basename(r["path"]): r for r in integrity.readiness([good, bad], manifest, vault)}
        self.assertTrue(report["good.pdf"]["ready"], report["good.pdf"])
        self.assertFalse(report["bad.pdf"]["ready"])

    def test_watch_sees_a_change(self):
        import threading
        import time
        path = build_pdf(self.path("w.pdf"))

        def modify():
            time.sleep(0.3)
            with open(path, "ab") as handle:
                handle.write(b"\n% appended by another program\n")
        threading.Thread(target=modify).start()
        events = integrity.watch(path, seconds=1.0, interval=0.1)
        self.assertGreaterEqual(len(events), 2)
        self.assertNotEqual(events[0]["sha256"], events[-1]["sha256"])


@needs_pymupdf
class RedactionTests(Tmp):
    def raw_text(self, path):
        doc = pymupdf.open(path)
        text = "".join(page.get_text() for page in doc)
        blobs = [doc.xref_stream(x) or b"" for x in range(1, doc.xref_length()) if doc.xref_is_stream(x)]
        meta = json.dumps(doc.metadata) + (doc.get_xml_metadata() or "")
        doc.close()
        return text, b"".join(blobs), meta

    def test_redacts_permanently_and_keeps_original(self):
        src = build_pdf(self.path("in.pdf"))
        before = integrity.sha256_file(src)
        out = self.path("out.pdf")
        report = redact.redact_pdf(src, out, fake_detector, staging_dir=self.path("staging"))
        self.assertEqual(report["pages"], 2)
        self.assertEqual(report["redactions"], 4)                       # SSN + email on each page
        text, streams, meta = self.raw_text(out)
        for secret in ("900-12-3456", "jane.testperson@example.com"):
            self.assertNotIn(secret, text)
            self.assertNotIn(secret.encode(), streams)
        self.assertNotIn("Jane Testperson", meta)                       # metadata scrubbed
        self.assertIn("Phone: 555-0142", text)                          # not detected -> kept
        self.assertEqual(integrity.sha256_file(src), before)
        self.assertEqual(os.listdir(self.path("staging")), [])           # no staging leftovers
        self.assertNotIn("900-12-3456", json.dumps(report))              # report holds no PII

    def test_detector_from_module_spec(self):
        sys.modules["synthetic_masker"] = type(sys)("synthetic_masker")
        sys.modules["synthetic_masker"].find = fake_detector
        src = build_pdf(self.path("in.pdf"), pages=1)
        report = redact.redact_pdf(src, self.path("out.pdf"), "synthetic_masker:find")
        self.assertEqual(report["redactions"], 2)

    def test_refuses_protected_and_encrypted(self):
        for name, builder in (("p.pdf", lambda p: build_purview_lookalike(p)),
                              ("pw.pdf", lambda p: build_pdf(p, encryption=pymupdf.PDF_ENCRYPT_AES_256,
                                                             user_pw="u", owner_pw="o")),
                              ("perm.pdf", lambda p: build_pdf(p, encryption=pymupdf.PDF_ENCRYPT_AES_256,
                                                               owner_pw="o", permissions=pymupdf.PDF_PERM_PRINT))):
            src = builder(self.path(name))
            with self.assertRaises(redact.RedactionError):
                redact.redact_pdf(src, self.path("out-" + name), fake_detector)
            self.assertFalse(os.path.exists(self.path("out-" + name)))

    def test_unlocatable_item_fails_closed(self):
        src = build_pdf(self.path("in.pdf"), pages=1)
        with self.assertRaises(redact.RedactionError) as ctx:
            redact.redact_pdf(src, self.path("out.pdf"), lambda text: ["text that is not on the page"])
        self.assertNotIn("text that is not on the page", str(ctx.exception))
        self.assertFalse(os.path.exists(self.path("out.pdf")))

    def test_bad_offsets_fail(self):
        src = build_pdf(self.path("in.pdf"), pages=1)
        with self.assertRaises(redact.RedactionError):
            redact.redact_pdf(src, self.path("out.pdf"), lambda text: [(5, 10 ** 6)])

    def test_never_overwrites_output(self):
        src = build_pdf(self.path("in.pdf"), pages=1)
        out = self.write("out.pdf", b"keep me")
        with self.assertRaises(redact.RedactionError):
            redact.redact_pdf(src, out, fake_detector)
        with open(out, "rb") as handle:
            self.assertEqual(handle.read(), b"keep me")

    def test_image_only_page_needs_review(self):
        doc = pymupdf.open()
        page = doc.new_page()
        pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 40, 40), False)
        pix.clear_with(200)
        page.insert_image(pymupdf.Rect(72, 72, 272, 272), pixmap=pix)
        src = self.path("scan.pdf")
        doc.save(src)
        doc.close()
        with self.assertRaises(redact.RedactionError):
            redact.redact_pdf(src, self.path("out.pdf"), fake_detector)
        report = redact.redact_pdf(src, self.path("out.pdf"), fake_detector, allow_image_pages=True)
        self.assertEqual(report["review_pages"], [1])

    def test_validation_catches_a_detector_that_still_matches(self):
        src = build_pdf(self.path("in.pdf"), pages=1)
        calls = {"n": 0}

        def stubborn(text):                 # finds nothing on the first pass, something on validation
            calls["n"] += 1
            return [] if calls["n"] == 1 else ["Account note"]
        with self.assertRaises(redact.RedactionError):
            redact.redact_pdf(src, self.path("out.pdf"), stubborn, staging_dir=self.path("st"))
        self.assertFalse(os.path.exists(self.path("out.pdf")))
        self.assertEqual(os.listdir(self.path("st")), [])

    def test_audit_has_no_content(self):
        src = build_pdf(self.path("in.pdf"), pages=1)
        log = AuditLog(self.path("audit.jsonl"))
        redact.redact_pdf(src, self.path("out.pdf"), fake_detector, audit=log)
        with open(self.path("audit.jsonl"), encoding="utf-8") as handle:
            content = handle.read()
        self.assertIn('"action": "redact"', content)
        self.assertNotIn("900-12-3456", content)
        with self.assertRaises(ValueError):
            log.write("x", text="secret")


@needs_pymupdf
class DoctorTests(Tmp):
    def doctor(self, *args):
        out = io.StringIO()
        with redirect_stdout(out):
            code = pdf_doctor.main(list(args) + ["--work-dir", self.path("work")])
        return code, out.getvalue()

    def test_diagnose_folder(self):
        build_pdf(self.path("ok.pdf"))
        self.write("broken.pdf", b"")
        code, out = self.doctor("diagnose", self.dir)
        self.assertEqual(code, 1)
        self.assertIn("OK (ok)", out)
        self.assertIn("EMPTY (damaged)", out)
        reports = os.listdir(self.path("work/reports"))
        self.assertEqual(len(reports), 1)

    def test_baseline_backup_readiness_flow(self):
        path = build_pdf(self.path("deck.pdf"))
        self.assertEqual(self.doctor("baseline", path)[0], 0)
        self.assertEqual(self.doctor("backup", path)[0], 0)
        code, out = self.doctor("readiness", path)
        self.assertEqual(code, 0, out)
        self.assertIn("READY", out)
        self.assertEqual(self.doctor("verify", path)[0], 0)

    def test_reproduce(self):
        code, out = self.doctor("reproduce", build_pdf(self.path("r.pdf")), "--repeat", "3")
        self.assertEqual(code, 0)
        self.assertIn("Bytes identical on every pass", out)

    def test_redact_cli(self):
        sys.modules["synthetic_masker2"] = type(sys)("synthetic_masker2")
        sys.modules["synthetic_masker2"].find = fake_detector
        src = build_pdf(self.path("in.pdf"), pages=1)
        code, out = self.doctor("redact", src, "--masker", "synthetic_masker2:find")
        self.assertEqual(code, 0, out)
        self.assertTrue(os.path.exists(self.path("in_REDACTED.pdf")))
        code, out = self.doctor("redact", src, "--masker", "synthetic_masker2:find")
        self.assertEqual(code, 1)                               # second run: output exists, not overwritten
        self.assertIn("NOT REDACTED", out)

    def test_perf(self):
        code, out = self.doctor("perf", build_pdf(self.path("p.pdf")))
        self.assertEqual(code, 0)
        self.assertIn("read+hash", out)


if __name__ == "__main__":
    unittest.main()
