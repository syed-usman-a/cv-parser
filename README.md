# CV email parser

[extract_applicants.py](extract_applicants.py) reads local email records and their PDF attachments, then writes one Excel row per email with the applicant’s name, phone, applied-for role, and stated visa status. The included dataset contains five fictional applications and a sixth record for Syed Usman Ali’s résumé.

## Run the example

From the project folder in Windows PowerShell, create a virtual environment and install the dependencies. If you already have the project environment, skip the first command.

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe extract_applicants.py demo_emails.json applicants.xlsx
```

The included inputs produce **6 applicant rows and 3 diagnostics**. Open [applicants.xlsx](applicants.xlsx) to see the results. Running the command again replaces that workbook.

- **Applicants** lists the four fields in input order. The parser prefers explicit email values and fills missing fields from the CV. Missing or ambiguous values appear as `Not stated`.
- **Diagnostics** identifies the email number and field involved in a conflict or read error. For example, Leon’s email names Data Analyst while his CV names Operations Analyst. His row uses Data Analyst and records the discrepancy. Conflicting current visa statuses yield `Not stated`.

## Open PDFs and email messages in the desktop app

After installing the requirements, launch the FreeSimpleGUI app from the project folder.

```powershell
.\.venv\Scripts\python.exe applicant_gui.py
```

Add standalone CV PDFs, saved Outlook or other email messages in `.eml` format, or a mix of both. Select the original EML to include its subject, message body, and attached PDFs in one applicant row. A standalone PDF produces its own row. Parse the selected files, review the results and diagnostics, then export the table to an Excel workbook.

## Parse email records from JSON

Create a UTF-8 JSON file containing a list of records like the one below. Use your file in place of `demo_emails.json` and choose an output workbook path. Each `pdf_path` is optional and can be absolute or relative to the JSON file. See [demo_emails.json](demo_emails.json) for the full example.

```json
[
  {
    "subject": "Application for Systems Engineer",
    "body": "My name is Ava Stone. I currently hold a Golden Visa.",
    "pdf_path": "ava_stone.pdf"
  }
]
```

The six included PDFs have extractable text. For scanned PDFs, install the optional Python packages `pdf2image` and `pytesseract`, put Poppler and Tesseract on your PATH, and install Tesseract’s English language data. OCR runs on pages without usable text. Set `"force_ocr": true` on a record to read every page of that attachment with OCR.

## Run the regression tests

```powershell
.\.venv\Scripts\python.exe -m unittest -v
```

The tests cover expired and conditional visa claims, CV headers with a job title beneath the name, and email introductions without punctuation. See [validation.md](validation.md) for sample-specific checks and OCR validation limits.
