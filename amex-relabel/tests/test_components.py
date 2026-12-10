"""PII rules, format detection, package scan and PDF redaction, on real synthetic files."""

import importlib.util
from pathlib import Path
import sys
import tempfile
import unittest
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import detect  # noqa: E402
import engine_pdf  # noqa: E402
import make_synthetic  # noqa: E402
import package_scan  # noqa: E402
from pii_rules import PiiRules, luhn_valid  # noqa: E402
import sanitize  # noqa: E402

HAVE_OPENPYXL = importlib.util.find_spec("openpyxl") is not None
HAVE_DOCX = importlib.util.find_spec("docx") is not None
HAVE_PYMUPDF = importlib.util.find_spec("pymupdf") is not None


def custom_names(text):
    """Example custom detector (masking.json: "custom_detector": "test_components:custom_names")."""
    for name in ("Avery Testwell", "Jordan Mockley"):
        start = text.find(name)
        while start != -1:
            yield start, start + len(name), "NAME"
            start = text.find(name, start + 1)


class RuleTests(unittest.TestCase):
    def setUp(self):
        self.rules = PiiRules()

    def test_detects_structured_pii(self):
        text = ("Mail avery.testwell1@example.com, call (555) 555-0142 or +1 555.555.0199, "
                "SSN 912-34-5678, cards 3782 822463 10005 and 4111-1111-1111-1111.")
        masked, counts = self.rules.mask_text(text)
        self.assertEqual(counts, {"EMAIL": 1, "PHONE": 2, "SSN": 1, "CARD": 2})
        self.assertEqual(masked, "Mail [EMAIL], call [PHONE] or [PHONE], SSN [SSN], cards [CARD] and [CARD].")

    def test_ignores_non_pii_numbers(self):
        for text in ("Invoice 1234567890123 (fails Luhn)", "Version 1.2.3 on 2024-01-15", "Zip 10001",
                     "Tenant 72f988bf-86f1-41af-91ab-2d7cd011db47", "Total 1,234,567.89", "ID CUST-00001"):
            self.assertEqual(self.rules.find(text), [], text)

    def test_luhn(self):
        self.assertTrue(luhn_valid("378282246310005"))
        self.assertFalse(luhn_valid("378282246310006"))

    def test_overlap_prefers_card_over_phone(self):
        self.assertEqual([f.kind for f in self.rules.find("5555 5555 5555 4444")], ["CARD"])

    def test_headers(self):
        cases = {"Full Name": "NAME", "Customer Name": "NAME", "E-mail": "EMAIL", "Mobile": "PHONE",
                 "SSN": "SSN", "Card Number": "CARD", "Date of Birth": "DOB", "Street Address": "ADDRESS",
                 "Username": None, "Notes": None, "Balance": None, "File name": None}
        for header, kind in cases.items():
            self.assertEqual(self.rules.header_kind(header), kind, header)

    def test_numbers(self):
        self.assertEqual(self.rules.number_kind(4111111111111111.0), "CARD")
        self.assertIsNone(self.rules.number_kind(1250.5))
        self.assertIsNone(self.rules.number_kind(True))

    def test_config_options(self):
        rules = PiiRules({
            "replacements": {"EMAIL": "<email removed>"},
            "strategies": {"CARD": "partial"},
            "custom_patterns": [{"kind": "ACCOUNT", "pattern": r"\bACCT-\d{6}\b"}],
            "custom_detector": "test_components:custom_names",
            "detect_unformatted_ssn": True,
        })
        masked, counts = rules.mask_text(
            "Avery Testwell, a@example.com, card 378282246310005, ACCT-123456, ssn 912345678")
        self.assertEqual(masked, "[NAME], <email removed>, card [CARD-0005], [ACCOUNT], ssn [SSN]")
        self.assertEqual(counts, {"NAME": 1, "EMAIL": 1, "CARD": 1, "ACCOUNT": 1, "SSN": 1})
        self.assertTrue(rules.is_masked_value("[CARD-0005]"))

    def test_example_config_loads(self):
        rules = PiiRules.load(Path(__file__).resolve().parents[1] / "masking.example.json")
        self.assertEqual(rules.policy("external_connections"), "fail")
        with tempfile.TemporaryDirectory() as folder:
            bad = Path(folder) / "masking.json"
            bad.write_text('{"custom_patterns": [{"kind": "X", "pattern": "("}]}')
            with self.assertRaises(ValueError):
                PiiRules.load(bad)
            with self.assertRaises(ValueError):
                PiiRules.load(Path(folder) / "missing.json")


class DetectTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def write(self, name, data):
        path = self.root / name
        path.write_bytes(data)
        return path

    def test_encrypted_office_files(self):
        rms = self.write("a.xlsx", detect.OLE_MAGIC + b"\0" * 64 + "DRMEncryptedDataSpace".encode("utf-16-le"))
        password = self.write("b.docx", detect.OLE_MAGIC + b"\0" * 64 + "StrongEncryptionDataSpace".encode("utf-16-le"))
        legacy = self.write("c.docx", detect.OLE_MAGIC + b"\0" * 64 + "WordDocument".encode("utf-16-le"))
        self.assertEqual((detect.identify(rms).family, detect.identify(rms).protection), ("excel", "purview"))
        self.assertEqual(detect.identify(password).protection, "password")
        state = detect.identify(legacy)
        self.assertEqual(state.protection, "legacy-binary")
        self.assertIn("legacy", detect.mismatch_message(state))

    def test_marker_split_across_chunks(self):
        marker = "DRMEncryptedDataSpace".encode("utf-16-le")
        data = detect.OLE_MAGIC + b"\0" * (100 - 8 - 5) + marker
        path = self.write("split.xlsx", data)
        found = detect.scan_markers(path, [marker], chunk_size=100)
        self.assertEqual(found, {marker})

    def test_pdfs(self):
        self.assertEqual(detect.identify(self.write("p.pdf", b"%PDF-1.7\n%%EOF")).protection, "none")
        self.assertEqual(detect.identify(self.write("e.pdf", b"%PDF-1.7\n/Encrypt 5 0 R\n")).protection, "password")
        self.assertEqual(detect.identify(self.write("m.pdf", b"%PDF-1.7\n/MicrosoftIRMServices\n")).protection,
                         "purview")

    def test_unknown_and_mismatch(self):
        state = detect.identify(self.write("x.xlsx", b"hello"))
        self.assertEqual(state.family, "unknown")
        self.assertIsNotNone(detect.mismatch_message(state))

    @unittest.skipUnless(HAVE_OPENPYXL and HAVE_DOCX, "needs openpyxl and python-docx")
    def test_real_packages(self):
        xlsx = make_synthetic.build(self.root / "s.xlsx", 3)
        docx = make_synthetic.build_docx(self.root / "s.docx", 3)
        self.assertEqual(detect.identify(xlsx).family, "excel")
        self.assertEqual(detect.identify(docx).family, "word")
        renamed = self.root / "renamed.xlsx"
        renamed.write_bytes(docx.read_bytes())
        self.assertIn("content is word", detect.mismatch_message(detect.identify(renamed)))


@unittest.skipUnless(HAVE_OPENPYXL and HAVE_DOCX, "needs openpyxl and python-docx")
class PackageScanTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.rules = PiiRules()

    def tearDown(self):
        self.tmp.cleanup()

    def test_finds_pii_in_every_part_of_synthetic_files(self):
        xlsx = package_scan.scan_package(make_synthetic.build(self.root / "s.xlsx", 5), self.rules)
        parts = {f["part"] for f in xlsx["findings"]}
        for part in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml", "xl/comments/comment1.xml",
                     "xl/workbook.xml", "docProps/core.xml", "xl/worksheets/_rels/sheet1.xml.rels"):
            self.assertIn(part, parts)
        docx = package_scan.scan_package(make_synthetic.build_docx(self.root / "s.docx", 5), self.rules)
        parts = {f["part"] for f in docx["findings"]}
        for part in ("word/document.xml", "word/header1.xml", "word/footer1.xml", "docProps/core.xml"):
            self.assertIn(part, parts)

    def test_split_runs_and_entities_are_joined(self):
        path = self.root / "runs.docx"
        with zipfile.ZipFile(path, "w") as package:
            package.writestr("[Content_Types].xml", "<Types>wordprocessingml</Types>")
            package.writestr("word/document.xml",
                             "<w:p><w:r><w:t>avery.test</w:t></w:r><w:r><w:t>well1@exa</w:t></w:r>"
                             "<w:r><w:t>mple.com</w:t></w:r></w:p><w:p><w:t>R&amp;D 912-34-5678</w:t></w:p>")
        kinds = {f["kind"] for f in package_scan.scan_package(path, self.rules)["findings"]}
        self.assertEqual(kinds, {"EMAIL", "SSN"})

    def test_clean_package_and_label_metadata(self):
        path = self.root / "clean.docx"
        with zipfile.ZipFile(path, "w") as package:
            package.writestr("[Content_Types].xml", "<Types>wordprocessingml</Types>")
            package.writestr("word/document.xml", "<w:p><w:t>Dear [NAME], we wrote to [EMAIL].</w:t></w:p>")
            package.writestr("docProps/custom.xml",
                             '<Properties><property name="MSIP_Label_aaaaaaaa-aaaa-4aaa-aaaa-aaaaaaaaaaaa_SiteId">'
                             "<vt:lpwstr>cccccccc-cccc-4ccc-cccc-cccccccccccc</vt:lpwstr></property></Properties>")
            package.writestr("xl/printerSettings/printerSettings1.bin", b"\0\1")
        result = package_scan.scan_package(path, self.rules)
        self.assertEqual(package_scan.summarize(result, self.rules), [])

    def test_binary_parts_follow_embedded_policy(self):
        path = self.root / "pic.docx"
        with zipfile.ZipFile(path, "w") as package:
            package.writestr("[Content_Types].xml", "<Types>wordprocessingml</Types>")
            package.writestr("word/media/image1.png", b"\x89PNG")
            package.writestr("word/vbaProject.bin", b"\0")
        result = package_scan.scan_package(path, self.rules)
        self.assertEqual(len(package_scan.summarize(result, self.rules)), 2)
        allow = PiiRules({"policies": {"embedded_content": "allow"}})
        self.assertEqual(package_scan.summarize(result, allow), [])


@unittest.skipUnless(HAVE_PYMUPDF, "needs PyMuPDF")
class PdfTests(unittest.TestCase):
    def setUp(self):
        import pymupdf
        self.pymupdf = pymupdf
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.rules = PiiRules()
        self.source = make_synthetic.build_pdf(self.root / "letter.pdf")

    def tearDown(self):
        self.tmp.cleanup()

    def all_text(self, path):
        """Return (text, open document); the caller closes the document."""
        document = self.pymupdf.open(str(path))
        return "".join(page.get_text() for page in document), document

    def test_redaction_removes_pii_and_other_text_carriers(self):
        original, document = self.all_text(self.source)
        document.close()
        self.assertTrue(self.rules.find(original))
        out = self.root / "out.pdf"
        result = engine_pdf.sanitize_pdf(self.source, out, "none", self.rules)
        self.assertEqual(result["problems"], [])
        self.assertEqual(result["masked"], {"CARD": 5, "EMAIL": 5, "PHONE": 5, "SSN": 5})
        text, document = self.all_text(out)
        try:
            self.assertEqual(self.rules.find(text), [])
            self.assertIn("Customer correspondence", text)   # non-PII text stays
            self.assertEqual(list(document[0].annots()), [])
            self.assertEqual(list(document[0].widgets()), [])
            self.assertEqual(document.get_toc(), [])
            self.assertFalse(document.metadata.get("author"))
        finally:
            document.close()
        self.assertNotIn(b"example.com", out.read_bytes())

    def test_purview_pdf_is_never_opened(self):
        path = self.root / "irm.pdf"
        path.write_bytes(b"%PDF-1.7\n/MicrosoftIRMServices\n")
        with self.assertRaises(engine_pdf.PdfBlocked) as caught:
            engine_pdf.sanitize_pdf(path, self.root / "x.pdf", "purview", self.rules)
        self.assertIn("OWNER", str(caught.exception))
        self.assertFalse((self.root / "x.pdf").exists())

    def test_permission_flags_are_enforced(self):
        pymupdf = self.pymupdf
        document = pymupdf.open(str(self.source))
        print_only = self.root / "print_only.pdf"
        document.save(str(print_only), encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw="owner-secret", user_pw="",
                      permissions=pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_ACCESSIBILITY)
        needs_password = self.root / "needs_password.pdf"
        document.save(str(needs_password), encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw="o2", user_pw="u2")
        document.close()
        self.assertEqual(detect.identify(print_only).protection, "password")

        with self.assertRaises(engine_pdf.PdfBlocked) as caught:
            engine_pdf.sanitize_pdf(print_only, self.root / "a.pdf", "password", self.rules)
        self.assertIn("MODIFY and COPY", str(caught.exception))
        self.assertIn("Printing permission", str(caught.exception))
        with self.assertRaises(engine_pdf.PdfBlocked):
            engine_pdf.sanitize_pdf(print_only, self.root / "b.pdf", "password", self.rules, owner_password="wrong")
        result = engine_pdf.sanitize_pdf(print_only, self.root / "c.pdf", "password", self.rules,
                                         owner_password="owner-secret")
        self.assertEqual(result["access"]["authenticated_as"], "owner")
        self.assertEqual(result["problems"], [])
        self.assertEqual(detect.identify(self.root / "c.pdf").protection, "none")

        with self.assertRaises(engine_pdf.PdfBlocked):
            engine_pdf.sanitize_pdf(needs_password, self.root / "d.pdf", "password", self.rules)
        result = engine_pdf.sanitize_pdf(needs_password, self.root / "e.pdf", "password", self.rules,
                                         user_password="u2")
        self.assertEqual(result["access"]["authenticated_as"], "user")

    def test_images_follow_policy(self):
        pymupdf = self.pymupdf
        document = pymupdf.open(str(self.source))
        pixmap = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 8, 8), False)
        document[0].insert_image(pymupdf.Rect(300, 600, 400, 700), pixmap=pixmap)
        with_image = self.root / "image.pdf"
        document.save(str(with_image))
        document.close()
        with self.assertRaises(engine_pdf.PdfBlocked):
            engine_pdf.sanitize_pdf(with_image, self.root / "f.pdf", "none", self.rules)
        remove = PiiRules({"policies": {"pdf_images": "remove"}})
        result = engine_pdf.sanitize_pdf(with_image, self.root / "g.pdf", "none", remove)
        self.assertEqual(result["problems"], [])
        check = pymupdf.open(str(self.root / "g.pdf"))
        self.assertEqual(check[0].get_images(), [])
        check.close()

    def test_pipeline_publishes_masked_pdf_needing_label(self):
        out = self.root / "out"
        out.mkdir()
        results = sanitize.process([self.source], self.rules, None, None, None, output_dir=out,
                                   staging_dir=self.root / "staging")
        self.assertEqual(results[0]["status"], "needs-label")
        self.assertTrue((out / "letter_Masked.pdf").is_file())
        self.assertEqual(list((self.root / "staging").iterdir()), [])


class MainTests(unittest.TestCase):
    def test_inspect_runs_without_office_for_pdfs(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "irm.pdf"
            path.write_bytes(b"%PDF-1.7\n/MicrosoftIRMServices\n")
            rows = sanitize.inspect_paths([path], 10)
            self.assertEqual(rows[0]["state"]["protection"], "purview")
            self.assertIsNone(rows[0]["label"])


if __name__ == "__main__":
    unittest.main()
