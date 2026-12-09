"""Parse local PDF and EML files into applicant rows and diagnostics."""

import re
from email import policy
from email.parser import BytesParser
from html.parser import HTMLParser
from pathlib import Path
from tempfile import TemporaryDirectory

from extract_applicants import FIELDS, MISSING, field_values, merge_fields, read_pdf, usable


class _EmailHTML(HTMLParser):
    _blocks = {"address", "article", "br", "div", "h1", "h2", "h3", "hr", "li", "p", "section", "tr"}
    _hidden = {"blockquote", "head", "script", "style", "title"}

    def __init__(self):
        super().__init__()
        self.parts = []
        self.hidden_depth = 0

    def handle_starttag(self, tag, attrs):
        if tag in self._hidden:
            self.hidden_depth += 1
        elif not self.hidden_depth and tag in self._blocks:
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in self._hidden and self.hidden_depth:
            self.hidden_depth -= 1
        elif not self.hidden_depth and tag in self._blocks:
            self.parts.append("\n")
        elif not self.hidden_depth and tag in {"td", "th"}:
            self.parts.append(" ")

    def handle_data(self, data):
        if not self.hidden_depth:
            self.parts.append(re.sub(r"\s+", " ", data))

    def text(self):
        return "\n".join(line for line in "".join(self.parts).splitlines() if line.strip())


def _email_body(message, report):
    for subtype in ("plain", "html"):
        try:
            part = message.get_body((subtype,))
            if part is None:
                continue
            body = part.get_content()
            if subtype == "html":
                parser = _EmailHTML()
                parser.feed(body)
                parser.close()
                body = parser.text()
            if usable(body):
                return body
        except (LookupError, ValueError) as exc:
            report("invalid_email", f"Could not decode text/{subtype} body: {exc}")
    return ""


def _pdf_parts(message):
    if message.get_content_maintype() == "multipart":
        for part in message.iter_parts():
            yield from _pdf_parts(part)
    elif (message.get_content_type() == "application/pdf"
          or (message.get_filename() or "").casefold().endswith(".pdf")):
        yield message


def _email_fields(path, report):
    with path.open("rb") as stream:
        message = BytesParser(policy=policy.default).parse(stream)
    for defect in message.defects:
        report("invalid_email", f"{path.name}: {type(defect).__name__}")
    email = field_values(_email_body(message, report), str(message.get("Subject", "")), email=True)

    cv = {field: [] for field in FIELDS}
    for index, part in enumerate(_pdf_parts(message), 1):
        label = f"PDF attachment {index}"
        if filename := part.get_filename():
            label += f" ({filename!r})"
        try:
            payload = part.get_payload(decode=True)
            if not payload:
                raise ValueError("No PDF bytes")
            with TemporaryDirectory() as directory:
                attachment_path = Path(directory) / "attachment.pdf"
                attachment_path.write_bytes(payload)
                text = read_pdf(
                    attachment_path, False,
                    lambda code, page, detail: report(code, f"{label}: {detail}", "PDF", page),
                )
                fields = field_values(text)
        except Exception as exc:
            report("unreadable_file", f"{label}: {exc}", "PDF")
            continue
        for field in FIELDS:
            cv[field].extend(fields[field])
    return email, cv


def parse_files(paths):
    """Return one row per input path and diagnostics keyed by 1-based input position."""
    rows, diagnostics = [], []
    for number, source in enumerate(paths, 1):
        def report(code, detail, field="", page=None):
            diagnostics.append((number, code, field, page, detail))

        row = [MISSING] * len(FIELDS)
        try:
            path = Path(source)
            suffix = path.suffix.casefold()
            if suffix == ".eml":
                row = merge_fields(*_email_fields(path, report), report)
            elif suffix == ".pdf":
                text = read_pdf(path, False, lambda code, page, detail: report(code, detail, "PDF", page))
                row = merge_fields(field_values(""), field_values(text), report)
            else:
                report("unsupported_file", f"Expected a PDF or EML file: {path}")
        except Exception as exc:
            report("unreadable_file", str(exc))
        rows.append(row)
    return rows, diagnostics
