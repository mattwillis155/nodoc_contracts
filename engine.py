"""Validation and document generation, shared by the single form and batch mode."""
import io
import math
import re
import zipfile
from datetime import date, datetime
from pathlib import Path

import yaml
from docx import Document
from docxtpl import DocxTemplate
from jinja2 import Environment, StrictUndefined
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).parent
TOR_COLUMN = "tor_file"


def load_config():
    raw = yaml.safe_load((ROOT / "config.yaml").read_text(encoding="utf-8"))
    types = raw["contract_types"]
    for spec in types.values():
        spec["fields"] = spec["fields"] + spec.pop("extra", [])
    return types


def is_blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def parse(field, value):
    """Convert one raw value to its proper type, or raise ValueError."""
    kind = field["type"]
    if kind == "text":
        return str(value).strip()
    if kind == "date":
        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, date):
            return value
        try:
            return date.fromisoformat(str(value).strip())
        except ValueError:
            raise ValueError("must be an Excel date or YYYY-MM-DD")
    if kind == "yesno":
        if isinstance(value, bool):
            return value
        word = str(value).strip().lower()
        if word in ("yes", "no"):
            return word == "yes"
        raise ValueError("must be Yes or No")
    try:
        number = float(str(value).replace(",", "").strip())
    except ValueError:
        raise ValueError("must be a number")
    if not math.isfinite(number) or number <= 0:
        raise ValueError("must be greater than zero")
    if kind == "percent" and not 1 <= number <= 100:
        raise ValueError("must be between 1 and 100 (enter 10 for 10%)")
    return number


def validate(spec, record):
    """Return (clean_values, errors). Errors are 'Field label: problem'."""
    clean, errors = {}, []
    # Switches come first in config order, so they are known before their amounts.
    for field in spec["fields"]:
        name, label = field["name"], field["label"]
        value = record.get(name)
        switch = field.get("when")
        if switch and not clean.get(switch):
            if not is_blank(value) and clean.get(switch) is False:
                errors.append(f"{label}: has a value but its switch is No")
            clean[name] = ""
            continue
        if is_blank(value):
            # A blank optional allowance means No; overtime status must be explicit.
            if name.endswith("_enabled"):
                clean[name] = False
            else:
                errors.append(f"{label}: required")
            continue
        try:
            clean[name] = parse(field, value)
        except ValueError as exc:
            errors.append(f"{label}: {exc}")
    start, end = clean.get("start_date"), clean.get("end_date")
    if start and end and end <= start:
        errors.append("End date: must be after the start date")
    return clean, errors


def check_tor(data):
    if not data:
        return "Terms of reference: a .docx file is required"
    try:
        Document(io.BytesIO(data))
    except Exception:
        return "Terms of reference: file is not a readable .docx"
    return None


def display(field, value):
    if value == "":
        return ""
    if field["type"] == "date":
        return f"{value.day} {value:%B %Y}"
    if field["type"] == "money":
        return f"{value:,.2f}"
    if field["type"] == "percent":
        return f"{value:g}"
    return value


def generate(spec, clean, tor_data):
    """Fill the template with validated values and return .docx bytes."""
    template = DocxTemplate(ROOT / "templates" / spec["template"])
    context = {f["name"]: display(f, clean[f["name"]]) for f in spec["fields"]}
    context["tor_content"] = template.new_subdoc(io.BytesIO(tor_data))
    # autoescape keeps characters such as & and < from corrupting the document
    template.render(context, Environment(undefined=StrictUndefined, autoescape=True))
    out = io.BytesIO()
    template.save(out)
    return out.getvalue()


def file_name(clean, spec):
    person = re.sub(r"[^\w\- ]", "", clean["employee_name"]).strip()[:60] or "Employee"
    return f"{person} - {spec['label'].split(' (')[0]} agreement.docx"


def excel_template(types, rows=None):
    """Build the input workbook. rows = {type_key: [record, ...]} to prefill."""
    book = Workbook()
    book.remove(book.active)
    for key, spec in types.items():
        sheet = book.create_sheet(spec["sheet"])
        columns = [f["name"] for f in spec["fields"]] + [TOR_COLUMN]
        sheet.append(columns)
        for record in (rows or {}).get(key, []):
            sheet.append([record.get(c) for c in columns])
        for index, name in enumerate(columns, start=1):
            head = sheet.cell(1, index)
            head.font = Font(bold=True)
            letter = head.column_letter
            sheet.column_dimensions[letter].width = max(18, len(name) + 4)
            field = next((f for f in spec["fields"] if f["name"] == name), None)
            kind = field["type"] if field else "text"
            for row in range(2, 202):
                cell = sheet.cell(row, index)
                if kind == "date":
                    cell.number_format = "yyyy-mm-dd"
                elif kind == "text":
                    cell.number_format = "@"  # stops Excel mangling phone numbers
            if kind == "yesno":
                dropdown = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
                dropdown.add(f"{letter}2:{letter}201")
                sheet.add_data_validation(dropdown)
        sheet.freeze_panes = "B2"
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


def run_batch(types, workbook_data, tor_files):
    """Generate every valid row. Returns (zip_bytes or None, report rows, count)."""
    try:
        book = load_workbook(io.BytesIO(workbook_data), data_only=True)
    except Exception:
        raise ValueError("That file could not be read as an .xlsx workbook.")
    if not any(spec["sheet"] in book.sheetnames for spec in types.values()):
        raise ValueError("No recognised sheets. Start from the Excel input template.")
    tors = {name.lower(): data for name, data in tor_files.items()}
    archive_data, report, count = io.BytesIO(), [], 0
    with zipfile.ZipFile(archive_data, "w", zipfile.ZIP_DEFLATED) as archive:
        for spec in types.values():
            if spec["sheet"] not in book.sheetnames:
                continue
            rows = book[spec["sheet"]].iter_rows(values_only=True)
            header = [str(h).strip() if h is not None else "" for h in next(rows, [])]
            expected = [f["name"] for f in spec["fields"]] + [TOR_COLUMN]
            missing = [c for c in expected if c not in header]
            if missing:
                report.append({"Sheet": spec["sheet"], "Row": 1, "Status": "Sheet skipped",
                               "Details": "Missing columns: " + ", ".join(missing)})
                continue
            for number, values in enumerate(rows, start=2):
                if all(is_blank(v) for v in values):
                    continue
                record = dict(zip(header, values))
                clean, errors = validate(spec, record)
                tor_name = str(record.get(TOR_COLUMN) or "").strip()
                tor = tors.get(tor_name.lower())
                if tor_name and tor is None:
                    errors.append(f"Terms of reference: '{tor_name}' was not uploaded")
                elif check_tor(tor):
                    errors.append(check_tor(tor))
                if not errors:
                    try:
                        document = generate(spec, clean, tor)
                    except Exception as exc:
                        errors.append(f"Could not generate: {exc}")
                if errors:
                    report.append({"Sheet": spec["sheet"], "Row": number,
                                   "Status": "Not generated", "Details": "; ".join(errors)})
                    continue
                count += 1
                name = f"{count:03d} {file_name(clean, spec)}"
                archive.writestr(name, document)
                report.append({"Sheet": spec["sheet"], "Row": number,
                               "Status": "Generated", "Details": name})
    return (archive_data.getvalue() if count else None), report, count
