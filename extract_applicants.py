"""Extract applicant-declared details locally. Run with --help for the JSON format."""

import argparse
import json
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


FIELDS = ("Name", "Phone", "Role", "Visa status")
MISSING = "Not stated"
FLAGS = re.I | re.M
NAME = re.compile(r"^(?:Name|Full name)[ \t]*:[ \t]*([^\r\n]+)$", FLAGS)
INTRO = re.compile(r"\bMy name is ([^\r\n.]+?)(?=\.|,?[ \t]+and[ \t]+I\b|$)", FLAGS)
SIGNATURE = re.compile(r"^(?:Kind regards|Regards|Best regards),?[ \t]*\n[ \t]*([^\r\n]+)$", FLAGS)
PHONE = re.compile(r"^(?:Phone|Mobile|Contact)(?: number)?[ \t]*:[ \t]*(\+?\d[\d ()\t.-]{5,}\d)[ \t]*$", FLAGS)
SUBJECT = re.compile(r"^Application(?:\s+for\b|\s*[:—-])\s*(.+)$", re.I)
ROLE = re.compile(r"^(?:Applied[- ]for role|Role applied for|Role)\s*:[ \t]*(.+)$", re.I)
APPLYING = re.compile(r"^(?:(?:I am|I['’]m)\s+)?applying for\s+(?:the\s+)?(.+?)(?=[.!?](?:\s|$)|$)", re.I)
THIRD_PARTY = re.compile(
    r"^\s*(?:(?:professional|personal|work)\s+)?(?:references?|referees?|recruiters?|employers?|"
    r"hiring manager|emergency contact|HR(?: contact)?|talent acquisition|recruitment team)"
    r"\b(?:\s*(?:#?\d+|name|phone|contact|details|information|\([^)]*\)))*\s*(?:[:—-]|$)", re.I)
SECTION = re.compile(r"^(?:applicant(?: details| information| contact)?|candidate(?: details| information)?|"
                     r"personal (?:details|information|profile)|my (?:details|contact information)|"
                     r"education|skills|visa (?:details|information))\s*:?$", re.I)
JOB_SECTION = re.compile(r"^(?:(?:professional|work|employment|career) (?:experience|history)|"
                         r"experience|(?:current|previous) (?:job|position|employment))\s*[:—-]?$", re.I)
SENDER_PROXY = re.compile(r"\b(?:on behalf of (?:the |my )?(?:candidate|applicant)|"
                          r"(?:the|my|our) (?:candidate|applicant)['’]s (?:CV|r[eé]sum[eé])|"
                          r"I(?: am|['’]m) (?:a |the )?(?:recruiter|hiring manager))\b", re.I)
QUOTED = re.compile(r"^(?:-{2,}\s*(?:original|forwarded) message|begin forwarded message:|"
                    r"on .+ wrote:|from:\s+.+)", re.I)
CV_EMAIL = re.compile(r"(?:e-?mail:\s*)?([\w.+-]+)@[\w-]+(?:\.[\w-]+)+", re.I)
CV_NAME = re.compile(r"[^\W\d_]+(?:[ '-][^\W\d_]+){1,5}")
CV_TITLE = re.compile(r"\b(?:engineer|developer|analyst|manager|coordinator|technician|"
                      r"designer|specialist|consultant|intern|director)\b", re.I)
CV_ORGANIZATION = re.compile(r"\b(?:company|corp|corporation|inc|ltd|llc|group|institute|"
                             r"university|college|school|foundation|team|labs?)\b", re.I)

VISA_PATTERNS = {
    "Citizen": r"\b(?:UAE|Emirati)\s+citizen\b",
    "Golden Visa": r"\bgolden\s+visa\b",
    "Green Visa": r"\bgreen\s+visa\b",
    "Blue Visa": r"\bblue\s+visa\b",
    "Virtual Work Visa": r"\bvirtual\s+work\s+visa\b",
    "Work/Employment Visa": r"\b(?:work\s*/\s*employment|employment|work)\s+visa\b",
    "Retirement Visa": r"\bretirement\s+visa\b",
    "Tourist/Visit Visas": r"\b(?:tourist|visit)(?:\s*/\s*(?:tourist|visit))?\s+visas?\b",
    "Transit Visas": r"\btransit\s+visas?\b",
}
# One alternation consumes "Virtual Work Visa" before a generic match can start inside it.
VISA = re.compile("|".join(f"(?P<v{i}>{pattern})" for i, pattern in enumerate(VISA_PATTERNS.values())), re.I)
VISA_LABELS = tuple(VISA_PATTERNS)
STATUS_PREFIX = re.compile(
    r"^(?:(?:(?:my )?(?:current visa(?: status)?|visa status|citizenship)(?:\s*:\s*|\s+is\s+))|"
    r"i\s+(?:(?:currently|now)\s+)?(?:hold|have)\s+|"
    r"(?:i am|i['’]m)\s+(?:(?:currently|now)\s+)?(?:on\s+|holding\s+)?|"
    r"(?:currently|now)\s+(?:on|hold|have|holding)\s+)", re.I)
ARTICLE = re.compile(r"(?:(?:a|an|the|valid|active|current|UAE(?!\s+citizen\b))\s+)*", re.I)
# Accept only direct claims. An unknown qualifier leaves the claim unclassified.
STATUS_SUFFIX = re.compile(
    r"(?:\s+holder)?(?:\s+in (?:the )?UAE)?(?:\s*[,(-]?\s*(?:which is )?(?:currently )?"
    r"(?:valid|active|current)\)?)?[ \t.]*", re.I)
NONCURRENT = re.compile(
    r"\b(?:not|never|expired|expires? in the past|cancelled|canceled|revoked|former(?:ly)?|"
    r"previous(?:ly)?|no longer|lapsed|pending|applied|eligible|eligibility|plan(?:ned)?|"
    r"intend(?:ed)?|hope|wish|awaiting|prospective|application|if|would|will)\b", re.I)
NEXT_CLAIM = (r"I\b|now\b|currently\b|not\s+(?:a|an)\b|(?:a |an )?(?:golden|green|blue|virtual|work|"
              r"employment|retirement|tourist|visit|transit|emirati|UAE)\b|"
              r"(?:previously|formerly)\s+(?:on|held|had)\b|(?:plan|intend)\s+to\b")
CLAUSE_BREAK = re.compile(r"(\s+(?:and|or|but|while|whereas|however)\s+|(?<=visa)\s*/\s*|"
                          r",\s*(?=(?:" + NEXT_CLAIM + r")))", re.I)


def visa_values(text):
    values = []
    # Keep an explicit withdrawal attached to the claim it qualifies.
    text = re.sub(r"(?<=visa)[.!]\s+(?=(?:it|this visa|that visa)\s+"
                  r"(?:(?:has been|has|was|is)\s+)?(?:expired|revoked|cancelled|canceled)\b)",
                  " ", text, flags=re.I)
    for sentence in re.split(r"[.;!\n]+", text):
        if "?" in sentence:
            sentence = sentence.rsplit("?", 1)[-1]
        if re.match(r"\s*(?:if|unless)\b", sentence, re.I):
            continue
        # Keep a trailing qualification with its status, including "(expired)" or
        # ", which is pending". Split commas only when another claim follows.
        sentence = re.sub(r",\s*(?=(?:but|and|while|whereas|however)\b)", " ", sentence, flags=re.I)
        shared = False
        sentence = re.sub(r"\s+(?:and|but|however)\s+(?=(?:it|that visa|this visa)\b)",
                          " ", sentence, flags=re.I)
        for part in CLAUSE_BREAK.split(sentence):
            part = part.strip()
            if not part:
                continue
            if part.lower() in ("but", "while", "whereas", "however"):
                shared = False
                continue
            if part.lower() in ("and", "or", ",", "/"):
                continue
            prefix = STATUS_PREFIX.match(part)
            if not prefix and not shared:
                continue
            obj = part[prefix.end():] if prefix else part
            if prefix and ":" in prefix[0] and (statement := STATUS_PREFIX.match(obj)):
                obj = obj[statement.end():]
            obj = obj[ARTICLE.match(obj).end():]
            match = VISA.match(obj)
            shared = bool(match and not NONCURRENT.search(part) and STATUS_SUFFIX.fullmatch(obj[match.end():]))
            if shared:
                values.append(VISA_LABELS[int(match.lastgroup[1:])])
    return values


def applicant_text(text, email):
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if email:
        for i, line in enumerate(lines):
            if QUOTED.match(line.strip()):
                lines = lines[:i]
                break
    kept = []
    proxy = email and SENDER_PROXY.search("\n".join(lines))
    excluded = bool(proxy)
    for index, raw in enumerate(lines):
        line = raw.strip()
        if SECTION.fullmatch(line):
            excluded = False
        if THIRD_PARTY.match(line) or JOB_SECTION.match(line):
            excluded = True
        # A recruiter's sign-off may identify the sender only on the line after the name.
        if re.fullmatch(r"(?:Kind regards|Regards|Best regards),?", line, re.I):
            if proxy or any(re.search(r"\b(?:recruiter|recruitment|talent acquisition|hiring manager|HR manager)\b",
                             following, re.I) for following in lines[index + 1:index + 4]):
                excluded = True
        if excluded or line.startswith(">"):
            kept.append("")
        else:
            kept.append(line)
    return "\n".join(kept)


def cv_header_name(lines, mailbox=None):
    # A bare address could belong to an organization, so check its username against the printed name.
    mailbox_words = set(re.findall(r"[^\W\d_]+", mailbox.split("+", 1)[0].casefold())) if mailbox else set()
    for candidate in reversed(lines):
        if not CV_NAME.fullmatch(candidate) or CV_TITLE.search(candidate):
            continue
        if mailbox:
            if CV_ORGANIZATION.search(candidate):
                continue
            words = re.findall(r"[^\W\d_]+", candidate.casefold())
            first, last = words[0], words[-1]
            spellings = {first, last, "".join(words), first + last, first[0] + last}
            if mailbox_words.isdisjoint(spellings):
                continue
        return candidate
    return None


def field_values(text, subject="", email=False):
    text = applicant_text(text, email)
    result = {field: [] for field in FIELDS}
    result["Name"] = [m[1].strip() for pattern in (NAME, INTRO, SIGNATURE) for m in pattern.finditer(text)
                      if not re.search(r"[:@\d]|\b(?:recruiter|referee|hiring manager)\b", m[1], re.I)]
    # Repeated labels and an explicit choice on a single phone line are both ambiguous.
    lines = text.splitlines()
    for index, line in enumerate(lines):
        contact_row = not email and "|" in line and "@" in line
        if not email and 0 < index < 12 and not result["Name"]:
            address = CV_EMAIL.fullmatch(line)
            if contact_row or address:
                mailbox = address[1] if address else None
                if candidate := cv_header_name(lines[:index], mailbox):
                    result["Name"].append(candidate)
        if contact_row:
            for segment in line.split("|"):
                if match := PHONE.fullmatch(segment.strip()):
                    result["Phone"].append(match[1])
                elif re.fullmatch(r"\+?\d[\d ().-]{5,}\d", segment.strip()):
                    result["Phone"].append(segment.strip())
        label = re.match(r"^((?:Phone|Mobile|Contact)(?: number)?\s*:\s*)(.*)$", line, re.I)
        if label:
            for value in re.split(r"\s+(?:or|/)\s+|\s*[,;|]\s*", label[2], flags=re.I):
                if match := PHONE.fullmatch(label[1] + value):
                    result["Phone"].append(match[1])
    if match := SUBJECT.fullmatch(subject.strip()):
        result["Role"].append(match[1].strip())
    for line in text.splitlines():
        if match := ROLE.fullmatch(line):
            result["Role"].append(match[1].strip())
        for sentence in re.split(r"(?<=[.!?])\s+|,?\s+and\s+(?=I\b|I['’]m\b)", line, flags=re.I):
            if match := APPLYING.match(sentence):
                role = re.sub(r"\s+(?:role|position|job)$", "", match[1].strip(), flags=re.I)
                result["Role"].append(role)
    result["Visa status"] = visa_values(text)
    for field in ("Name", "Role"):
        result[field] = [part for value in result[field]
                         for part in re.split(r"\s+(?:or|/)\s+|\s*\|\s*", value, flags=re.I)]
    if subject:
        subject_fields = field_values(subject)
        for field in FIELDS:
            result[field].extend(subject_fields[field])
    return result


def usable(text):
    return bool(text and any(char.isalnum() for char in text))


def ocr_page(path, number, report):
    try:
        from pdf2image import convert_from_path
        from pdf2image.exceptions import PopplerNotInstalledError
    except ImportError as exc:
        report("missing_ocr_dependency", number, str(exc))
        return ""
    try:
        images = convert_from_path(str(path), dpi=300, first_page=number, last_page=number)
        if len(images) != 1:
            for image in images:
                image.close()
            raise ValueError("Renderer did not return one image")
    except (PopplerNotInstalledError, FileNotFoundError) as exc:
        report("missing_ocr_dependency", number, f"Poppler: {exc}")
        return ""
    except Exception as exc:
        report("render_failure", number, str(exc))
        return ""
    with images[0] as image:
        try:
            import pytesseract
        except ImportError as exc:
            report("missing_ocr_dependency", number, str(exc))
            return ""
        try:
            text = pytesseract.image_to_string(image, lang="eng")
            if not usable(text):
                raise ValueError("OCR produced no alphanumeric text")
            return text
        except pytesseract.TesseractNotFoundError as exc:
            report("missing_ocr_dependency", number, str(exc))
        except Exception as exc:
            code = "missing_ocr_dependency" if re.search(
                r"eng\.traineddata|failed loading language ['\"]eng", str(exc), re.I) else "ocr_failure"
            report(code, number, str(exc))
        return ""


def read_pdf(path, force, report):
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        report("missing_pdf_dependency", None, str(exc))
        return ""
    pages = []
    try:
        with path.open("rb") as stream:
            reader = PdfReader(stream)
            for index in range(len(reader.pages)):
                number = index + 1
                text = ""
                if not force:
                    try:
                        text = reader.pages[index].extract_text()
                    except Exception as exc:
                        report("text_extraction_error", number, str(exc))
                if not usable(text):
                    text = ocr_page(path, number, report)
                pages.append(text)
    except Exception as exc:
        report("unreadable_file", None, str(exc))
    return "\n".join(pages)


def unique(field, values):
    found = {}
    for value in values:
        value = value.strip()
        if not value or value.casefold() in {"not stated", "unknown", "n/a", "not provided", "none"}:
            continue
        key = re.sub(r"[ ()\t.\-]", "", value) if field == "Phone" else " ".join(value.casefold().split())
        found.setdefault(key, value)
    return found


def merge_fields(email, cv, report):
    row = []
    for field in FIELDS:
        first, second = unique(field, email[field]), unique(field, cv[field])
        selected = first or second
        value = next(iter(selected.values())) if len(selected) == 1 else MISSING
        if len(selected) > 1:
            source = "email" if first else "CV"
            report("ambiguous_values", f"Multiple {source} values: " + " | ".join(selected.values()), field)
        if first and second and first.keys() != second.keys():
            if field == "Visa status":
                value = MISSING
            report("source_contradiction", "Email: " + " | ".join(first.values()) +
                   ". CV: " + " | ".join(second.values()), field)
        row.append(value)
    return row


def extract(records, base):
    rows, diagnostics = [], []
    for number, record in enumerate(records, 1):
        def report(code, detail, field="", page=None):
            diagnostics.append((number, code, field, page, detail))

        if not isinstance(record, dict):
            report("invalid_email", "Expected an object")
            rows.append([MISSING] * len(FIELDS))
            continue
        def string(key):
            value = record.get(key, "")
            if not isinstance(value, str):
                report("invalid_input", f"{key} must be a string")
                return ""
            return value
        email = field_values(string("body"), string("subject"), email=True)
        path = string("pdf_path") if record.get("pdf_path") is not None else ""
        force = record.get("force_ocr", False)
        if not isinstance(force, bool):
            report("invalid_input", "force_ocr must be a JSON boolean. Used false.")
            force = False
        cv_text = read_pdf(base / path, force, lambda c, p, d: report(c, d, "PDF", p)) if path else ""
        rows.append(merge_fields(email, field_values(cv_text), report))
    return rows, diagnostics


def write_workbook(path, rows, diagnostics):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Applicants"
    notes = workbook.create_sheet("Diagnostics")
    for ws, headers, data, widths in (
        (sheet, FIELDS, rows, (30, 28, 42, 28)),
        (notes, ("Email #", "Diagnostic", "Field", "PDF page", "Detail"), diagnostics, (12, 31, 18, 12, 85)),
    ):
        ws.append(headers)
        for row_index, values in enumerate(data, start=2):
            for col_index, value in enumerate(values, start=1):
                if isinstance(value, str):
                    value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value)
                cell = ws.cell(row_index, col_index, value)
                if isinstance(value, str):
                    cell.data_type = "s"
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
        for index, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(index)].width = width
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor="174B50")
            cell.font = Font(name="Calibri", bold=True, color="FFFFFF")
        ws.row_dimensions[1].height = 24
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
    table = Table(displayName="Applicants", ref=f"A1:D{sheet.max_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)
    workbook.save(path)


def main():
    parser = argparse.ArgumentParser(description=__doc__, epilog="Input: JSON list of objects with subject, body, optional pdf_path (relative to the JSON file), and optional boolean force_ocr.")
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    records = json.loads(args.input.read_text(encoding="utf-8-sig"))
    if not isinstance(records, list):
        parser.error("Expected a JSON list of emails")
    rows, diagnostics = extract(records, args.input.resolve().parent)
    write_workbook(args.output, rows, diagnostics)
    print(f"{len(rows)} applicant rows, {len(diagnostics)} diagnostics")


if __name__ == "__main__":
    main()
