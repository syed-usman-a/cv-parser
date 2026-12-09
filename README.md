
# CV email parser

The desktop app reads local CV PDFs and saved email messages (`.eml`), extracts the applicant’s name, phone, applied-for role, and stated visa status, and exports the results to Excel.

## Run the desktop app on a new computer

1. Download or copy the project source and extract it if it came as a ZIP. Open the folder containing `applicant_gui.py`, `applicant_inputs.py`, `extract_applicants.py`, and `requirements.txt`. The older Part 2 submission ZIP contains the command-line exercise only.
2. Install Python 3.13 with Tcl/Tk support and open a desktop session. [Download Python](https://www.python.org/downloads/)
3. Open PowerShell or Terminal **in the project folder**. Run the three commands for your system below. They create a virtual environment on your computer, install the dependencies, and launch the app. On later visits, run only the last command from the same folder.

### Windows (PowerShell)

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe applicant_gui.py
```

If PowerShell cannot find `py`, run `python --version`. If it reports Python 3.13, use `python -m venv .venv` for the first command.

### macOS or Linux (Terminal)

```sh
python3.13 -m venv .venv
./.venv/bin/python -m pip install -r requirements.txt
./.venv/bin/python applicant_gui.py
```

If your Python 3.13 executable is named `python3`, use that for the first command. The desktop workflow has been tested on Windows. The macOS and Linux instructions use the standard Python virtual environment layout.

### Try one CV

Click **Add files…**, select the included `ava_stone.pdf`, then click **Parse files**. The Applicants tab should show **Ava Stone**, **Systems Engineer**, and **Golden Visa**. Click **Export workbook…** to save the results. You can also select several PDFs and EMLs together. Each EML produces one applicant row using its subject, body, and attached PDFs. The Diagnostics tab shows conflicts and read errors.

If the app reports a missing Tkinter or Tcl/Tk installation, run `py -3.13 -m tkinter` on Windows or `python3.13 -m tkinter` on macOS/Linux. A small test window should appear. If it fails, install Tcl/Tk support for that Python interpreter. [Python’s Tkinter documentation](https://docs.python.org/3.13/library/tkinter.html)

<img width="568" height="272" alt="applicant-gui" src="https://github.com/user-attachments/assets/02e5c532-3c96-41c7-916b-25c152745546" />

## Parse email records from JSON

To run the command-line example in the same environment on Windows:

```powershell
.\.venv\Scripts\python.exe extract_applicants.py demo_emails.json applicants.xlsx
```

On macOS/Linux, substitute `./.venv/bin/python` for the Windows interpreter path. The command writes **Applicants** and **Diagnostics** sheets and replaces any existing workbook at the output path.

The example JSON includes five fictional applications and a sixth record referencing a personal CV. The Git checkout includes the five fictional PDFs. To run just those five examples, save a copy of the JSON beside the original with the sixth record removed, then pass the copy’s filename to the command.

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

The sample PDFs have extractable text. For scanned PDFs, install the optional Python packages `pdf2image` and `pytesseract`, put Poppler and Tesseract on your PATH, and install Tesseract’s English language data. OCR runs on pages without usable text. Set `"force_ocr": true` on a record to read every page of that attachment with OCR.

## Run the regression tests

```powershell
.\.venv\Scripts\python.exe -m unittest -v
```

The tests cover expired and conditional visa claims, CV headers with a job title beneath the name, and email introductions without punctuation. See [validation.md](validation.md) for sample-specific checks and OCR validation limits.
