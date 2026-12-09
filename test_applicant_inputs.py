import unittest
from email.message import EmailMessage
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from applicant_inputs import parse_files
from extract_applicants import FIELDS, MISSING, extract, field_values


SAMPLES = Path(__file__).resolve().parent


class ApplicantInputTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)

    def write_email(self, message):
        path = self.directory / "application.EML"
        path.write_bytes(message.as_bytes())
        return path

    def test_standalone_pdf_extracts_fields(self):
        self.assertEqual(
            parse_files([str(SAMPLES / "ava_stone.pdf")]),
            ([["Ava Stone", "+1 (202) 555-0101", "Systems Engineer", "Golden Visa"]], []),
        )

    def test_standalone_pdfs_with_email_only_contact_extract_names(self):
        paths = [SAMPLES / "sam_rivera.pdf", SAMPLES / "noor_ellis.pdf"]
        self.assertEqual(parse_files(paths), ([
            ["Sam Rivera", MISSING, "Lab Technician", MISSING],
            ["Noor Ellis", MISSING, "Project Coordinator", MISSING],
        ], []))

    def test_cv_email_header_allows_a_job_title_and_initial(self):
        text = "Ava Stone\nSystems Engineer\nastone27@example.com"
        self.assertEqual(field_values(text)["Name"], ["Ava Stone"])
        self.assertEqual(field_values(text, email=True)["Name"], [])

    def test_cv_email_header_does_not_treat_organizations_or_references_as_applicants(self):
        for text in (
            "Cedar Valley\ninfo@example.com",
            "Northbank Institute of Technology\nnorthbank@example.com",
            "Professional references:\nMorgan North\nmorgan.north@example.com",
        ):
            with self.subTest(text=text):
                self.assertEqual(field_values(text)["Name"], [])

    def test_eml_prefers_plain_and_matches_legacy_merge(self):
        subject = "Application for Data Analyst"
        body = "Name: Email Applicant\nVisa status: Green Visa\n"
        pdf = SAMPLES / "demo_cv.pdf"
        message = EmailMessage()
        message["Subject"] = subject
        message.set_content(body)
        message.add_alternative("<p>Name: HTML Applicant</p>", subtype="html")
        message.add_attachment(pdf.read_bytes(), maintype="application", subtype="pdf", filename="cv.pdf")

        actual = parse_files([self.write_email(message)])
        self.assertEqual(actual, extract([{"subject": subject, "body": body, "pdf_path": pdf.name}], SAMPLES))
        rows, diagnostics = actual
        self.assertEqual(rows, [["Email Applicant", "+1 (202) 555-0102", "Data Analyst", MISSING]])
        self.assertEqual([item[1:4] for item in diagnostics], [
            ("source_contradiction", "Name", None),
            ("source_contradiction", "Role", None),
            ("source_contradiction", "Visa status", None),
        ])

    def test_html_only_body_preserves_fields_and_omits_quoted_mail(self):
        message = EmailMessage()
        message.set_content(
            "<head><title>Name: Hidden Name</title></head>"
            "<div>Role: Support&nbsp;Analyst<br>Visa status: Green Visa</div>"
            "<table><tr><td>Phone:</td><td>202-555-0100</td></tr></table>"
            "<style>Name: Hidden Name</style><script>Name: Hidden Name</script>"
            "<p>Kind regards,</p><p>Ava <strong>Stone</strong></p>"
            "<blockquote><p>Name: Quoted Sender</p><p>Role: Recruiter</p></blockquote>",
            subtype="html",
        )
        self.assertEqual(
            parse_files([self.write_email(message)]),
            ([["Ava Stone", "202-555-0100", "Support Analyst", "Green Visa"]], []),
        )

    def test_attachments_share_one_row_and_use_generated_paths(self):
        message = EmailMessage()
        message.set_content("")
        message.add_attachment(
            b"one", maintype="application", subtype="pdf", filename=r"..\..\CON: other <cv>.pdf",
        )
        message.add_attachment(
            b"two", maintype="application", subtype="octet-stream", filename="other.PDF",
        )
        message.add_attachment(b"bad", maintype="application", subtype="pdf", filename="broken")
        message.add_attachment(b"ignored", maintype="text", subtype="plain", filename="notes.txt")
        paths_used = []

        def read_attachment(path, force, report):
            self.assertFalse(force)
            self.assertEqual(path.name, "attachment.pdf")
            paths_used.append(path)
            payload = path.read_bytes()
            if payload == b"bad":
                report("ocr_failure", 2, "No text recognized")
                return ""
            if payload == b"one":
                return "Name: Ava Stone\nPhone: +1 (202) 555-0100\nReferences:\nName: Other Person"
            self.assertEqual(payload, b"two")
            return "Name: ava stone\nPhone: +12025550100\nRole: Analyst or Engineer\nVisa status: Green Visa"

        with patch("applicant_inputs.read_pdf", side_effect=read_attachment):
            rows, diagnostics = parse_files([self.write_email(message)])
        self.assertEqual(rows, [["Ava Stone", "+1 (202) 555-0100", MISSING, "Green Visa"]])
        self.assertEqual(diagnostics, [
            (1, "ocr_failure", "PDF", 2, "PDF attachment 3 ('broken'): No text recognized"),
            (1, "ambiguous_values", "Role", None, "Multiple CV values: Analyst | Engineer"),
        ])
        self.assertEqual(len(set(paths_used)), 3)
        self.assertTrue(all(not path.exists() for path in paths_used))

    def test_file_errors_preserve_input_order_and_later_rows(self):
        bad_pdf = self.directory / "bad.pdf"
        bad_pdf.write_bytes(b"not a PDF")
        message = EmailMessage()
        message.set_content("Name: Ava Stone")
        paths = [
            self.directory / "missing.eml", self.directory / "missing.pdf", bad_pdf,
            self.directory / "unsupported.txt", self.write_email(message),
        ]

        rows, diagnostics = parse_files(iter(paths))
        self.assertEqual(rows[:4], [[MISSING] * len(FIELDS) for _ in range(4)])
        self.assertEqual(rows[4:], [["Ava Stone", MISSING, MISSING, MISSING]])
        self.assertEqual([item[:4] for item in diagnostics], [
            (1, "unreadable_file", "", None),
            (2, "unreadable_file", "PDF", None),
            (3, "unreadable_file", "PDF", None),
            (4, "unsupported_file", "", None),
        ])
