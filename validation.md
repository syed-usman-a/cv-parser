# Applicant extraction verification

The workbook uses five synthetic emails and five synthetic one-page text CVs, plus a sixth attachment-only input for the supplied personal CV. All 20 sample cells in the saved Excel table matched the expected values below. The table occupies A1:D7 on the Applicants sheet, in input order. The Diagnostics sheet contains three records.

| Email | Source check |
|---|---|
| 1 | Ava Stone's label and signature agree. The formatted phone comes from the body and Systems Engineer from the subject. She holds a Golden Visa and has only applied for a Blue Visa. |
| 2 | Leon Park signed the email and applied for the Data Analyst position. His CV supplies the phone and Virtual Work Visa. Its Operations Analyst target conflicts with the email, producing one diagnostic. |
| 3 | Sam Rivera introduced themself and applied for Lab Technician in the subject. The phone appears only in quoted mail. Both phone and status are **Not stated** because the applicant only mentions a planned Green Visa and denies holding a Golden Visa. |
| 4 | Noor Ellis applied for Project Coordinator. Two distinct phones and two affirmative current statuses produce **Not stated** in both fields and two separate diagnostics. |
| 5 | Taylor Reed signed the email, provided a dotted phone number, named the Design Engineer role, and explicitly stated UAE citizenship. The professional reference's name and number were excluded. |

## Visa and field checks

All 38 visa examples passed. They cover all nine labels, both explicit citizenship terms, the Virtual Work Visa overlap, missing and keyword-only status, third-party claims, negation, former and expired status, eligibility, applications, future intentions, conditional wording, multiple clauses, and conflicting values. Separate extraction checks exercised reference, recruiter and employer blocks, current-job exclusion, equivalent phone formatting, and disagreements within and across sources.

## PDF checks

| Scenario | Executed check |
|---|---|
| Text PDF | Real pypdf extraction returned the text. The OCR function received no calls. |
| Scanned PDF | A real image-only PDF yielded empty text. Poppler rendered only page 1 at 300 DPI. A substitute for the recognizer verified the image and the English language argument and returned test text. |
| Mixed PDF | A real three-page PDF contained text, an image, then text. Poppler rendered only page 2. The output placed the substitute recognition result between the two extracted pages. |
| Failed OCR | An injected engine error on page 2 produced an OCR failure diagnostic. The other two PDF pages, the email name, and the following email survived. |
| Incorrect text layer | The default path accepted a deliberately incorrect alphanumeric layer. With forced OCR, the same page was rendered. A separate forced run skipped text extraction and rendered all three pages in order. Recognition used the substitute. |
| Other failures | A real punctuation-only text layer and an injected extraction exception both triggered rendering. Missing and malformed files produced unreadable-file diagnostics. A missing Python OCR package occurred naturally. Injected failures verified separate reporting for rendering errors and missing Poppler or Tesseract executables. |

**End-to-end character recognition was not run.** Poppler was available. The environment lacked pytesseract and a local Tesseract executable. These checks verify the OCR control flow, rendering, page order and error handling. They do not measure transcription accuracy.

## Run on local emails

Use Python 3.10 or later with openpyxl and pypdf. For OCR, install pdf2image and pytesseract in that environment, plus local Poppler and Tesseract with English language data. Put the Poppler and Tesseract executables on PATH.

```text
python extract_applicants.py demo_emails.json applicants.xlsx
```

Replace the demonstration JSON file with a UTF-8 JSON list containing one object per email. Each object takes a subject and body, an optional pdf_path relative to the JSON file or absolute, and an optional boolean force_ocr that defaults to false. Keep the six PDF attachments beside demo_emails.json when running the demonstration.

Explicit email values take priority for name, phone and role. The extractor compares the CV for contradictions and uses it to fill absent fields. Ambiguity within the selected source yields **Not stated**. Distinct affirmative current visa categories also yield **Not stated**, including disagreements across sources. The regular expressions recognize explicit statements and common contact blocks. Unusual wording and layouts can require review.

Scans need locally installed Tesseract and Poppler. A plausible but incorrect text layer can pass the automatic check. Set force_ocr to true for that email to bypass the layer. A malformed PDF may prevent page enumeration or rendering, and an image can be too degraded for OCR.
