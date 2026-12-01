"""Extract invoice data from PDFs and photos into a clean, validated Excel file.

Two extraction engines:
  rules  - fast, free, offline. Reads the PDF text layer with label patterns and tables.
  ai     - Claude reads the document (PDF or photo) and returns JSON that follows a fixed schema.

--mode auto (default) tries the free rules engine first and sends a file to
Claude only when the rules result fails a check or the file is an image. That
keeps API cost close to zero. Every result goes through the same checks:
missing fields, subtotal + tax = total, line items = subtotal, qty x price = amount,
due date after invoice date, and duplicate invoices.

    python extract_invoices.py samples/invoices
    python extract_invoices.py inbox/ --mode ai --out results/
"""
import argparse
import base64
import csv
import json
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
DEFAULT_MODEL = "claude-haiku-5-5"
IMAGE_TYPES = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp", ".gif": "image/gif"}
FIELDS = ["vendor_name", "vendor_tax_id", "invoice_number", "invoice_date", "due_date", "currency",
          "bill_to", "subtotal", "tax_amount", "tax_rate_percent", "total"]
TOL = 0.02

AMOUNT = r"(?:[A-Z]{3}\s*)?[€$£]?\s*-?\d[\d.,\s]*\d(?:\s*[€$£])?(?:\s*[A-Z]{3})?|-?\d(?:\s*[€$£])?"
MONTHS = r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?"
DATE_TOKEN = re.compile(
    rf"(\d{{4}}-\d{{1,2}}-\d{{1,2}}|\d{{1,2}}[./]\d{{1,2}}[./]\d{{2,4}}|\d{{1,2}}\s+{MONTHS}\s+\d{{4}}|{MONTHS}\s+\d{{1,2}},?\s+\d{{4}})",
    re.I,
)


# ---------------------------------------------------------------- parsing helpers

def parse_amount(text):
    """'$1,234.56' / '1.234,56 €' / 'GBP 99' -> float, or None."""
    if text is None:
        return None
    if isinstance(text, (int, float)):
        return round(float(text), 2)
    s = re.sub(r"[^\d,.\-]", "", str(text))
    if not re.search(r"\d", s):
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        head, _, tail = s.rpartition(",")
        s = f"{head.replace(',', '')}.{tail}" if len(tail) in (1, 2) else s.replace(",", "")
    elif s.count(".") > 1:
        head, _, tail = s.rpartition(".")
        s = f"{head.replace('.', '')}.{tail}" if len(tail) in (1, 2) else s.replace(".", "")
    try:
        return round(float(s), 2)
    except ValueError:
        return None


def parse_date(text, day_first=False):
    """Return ISO 'YYYY-MM-DD' for the first date found in text, else None."""
    if not text:
        return None
    m = DATE_TOKEN.search(str(text))
    if not m:
        return None
    token = re.sub(r"\s+", " ", m.group(1).replace(",", ", ")).replace(" ,", ",").strip()
    token = re.sub(r"(?i)\bsept\b", "Sep", token).replace(".,", ",")
    if re.fullmatch(r"\d{1,2}[/]\d{1,2}[/]\d{2,4}", token):
        a, b, _ = (int(x) for x in token.split("/"))
        if a > 12:
            day_first = True
        elif b > 12:
            day_first = False
    formats = ["%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y", "%d %b %Y", "%d %B %Y", "%b %d, %Y", "%B %d, %Y",
               "%b %d %Y", "%B %d %Y"]
    formats += ["%d/%m/%Y", "%d/%m/%y"] if day_first else ["%m/%d/%Y", "%m/%d/%y"]
    for fmt in formats:
        try:
            return datetime.strptime(token.replace(".", "") if "%b" in fmt or "%B" in fmt else token, fmt).date().isoformat()
        except ValueError:
            continue
    return None


def detect_currency(text):
    t = text.upper()
    for code in ("USD", "EUR", "GBP", "CAD", "AUD", "TRY", "CHF"):
        if re.search(rf"\b{code}\b", t):
            return code
    counts = {"EUR": text.count("€"), "GBP": text.count("£"), "USD": text.count("$")}
    best = max(counts, key=counts.get)
    return best if counts[best] else None


# ---------------------------------------------------------------- rules engine

LABELS = {
    "subtotal": r"sub\s*-?\s*total|net\s+amount|net\s+total|total\s+net|net",
    "tax": r"sales\s+tax|vat|gst|hst|tax|mwst",
    "total": r"total\s+due|amount\s+due|balance\s+due|grand\s+total|total\s+amount|invoice\s+total|total",
}


def find_amount_line(lines, label_pattern):
    rx = re.compile(rf"^(?:{label_pattern})\b[^\n]*?({AMOUNT})\s*$", re.I)
    for line in reversed(lines):
        m = rx.match(line.strip())
        if m:
            return parse_amount(m.group(1)), line
    return None, None


def first_date_after(text, label_pattern, day_first):
    for m in re.finditer(rf"(?:{label_pattern})\s*[:.]?\s*([^\n]*)", text, re.I):
        d = parse_date(m.group(1), day_first)
        if d:
            return d
    return None


def table_items(tables):
    keys = {
        "description": ("description", "item", "service", "product", "details"),
        "quantity": ("qty", "quantity", "hours", "hrs", "units"),
        "unit_price": ("unit price", "price", "rate", "unit cost"),
        "amount": ("amount", "line total", "total", "ext"),
    }
    for table in tables:
        if not table or len(table) < 2:
            continue
        header = [(h or "").strip().lower() for h in table[0]]
        col = {}
        for field, words in keys.items():
            for i, h in enumerate(header):
                if i not in col.values() and any(h == w or h.startswith(w) for w in words):
                    col[field] = i
                    break
        if "description" not in col or "amount" not in col:
            continue
        items = []
        for row in table[1:]:
            desc = (row[col["description"]] or "").strip()
            amount = parse_amount(row[col["amount"]])
            if not desc or amount is None:
                continue
            items.append({
                "description": desc,
                "quantity": parse_amount(row[col["quantity"]]) if "quantity" in col else None,
                "unit_price": parse_amount(row[col["unit_price"]]) if "unit_price" in col else None,
                "amount": amount,
            })
        if items:
            return items
    return []


def text_items(lines):
    num = r"[€$£]?\s?\d[\d.,]*"
    rx_cols = re.compile(rf"^(?P<desc>[A-Za-z].*?)\s+(?P<qty>\d+(?:[.,]\d+)?)\s+(?P<unit>{num}\s?[€$£]?)\s+(?P<amt>{num}\s?[€$£]?)$")
    rx_at = re.compile(rf"^(?P<qty>\d+(?:[.,]\d+)?)\s*[x×]\s*(?P<desc>.+?)\s*@\s*(?P<unit>{num})\s*=\s*(?P<amt>{num})\s*$", re.I)
    items = []
    for line in lines:
        line = line.strip()
        m = rx_at.match(line) or rx_cols.match(line)
        if not m:
            continue
        q, u, a = parse_amount(m.group("qty")), parse_amount(m.group("unit")), parse_amount(m.group("amt"))
        if None in (q, u, a) or abs(q * u - a) > TOL:
            continue
        items.append({"description": m.group("desc").strip(" -"), "quantity": q, "unit_price": u, "amount": a})
    return items


def extract_rules(path):
    with pdfplumber.open(path) as pdf:
        pages = [(p.extract_text() or "", p.extract_tables()) for p in pdf.pages]
    text = "\n".join(t for t, _ in pages)
    if len(text.strip()) < 20:
        raise ValueError("no text layer (scanned PDF) - needs AI mode or OCR")
    lines = [l for l in text.splitlines() if l.strip()]
    currency = detect_currency(text)
    day_first = currency not in ("USD", "CAD")

    vendor = re.sub(r"(?i)\b(tax\s+)?invoice\b", "", lines[0]).strip(" -|:") if lines else None
    num = re.search(r"(?:invoice\s*(?:no\.?|number|#)|inv\.?\s*(?:no\.?|#))\s*[:#.]?\s*([A-Z0-9][A-Z0-9\-/.]{2,})", text, re.I)
    tax_id = re.search(r"(?:tax\s*id|vat\s*reg(?:istration)?\.?\s*no\.?|vat\s*no\.?|ust-?idnr\.?|ein)\s*[:.]?\s*([A-Z]{0,2}\s?\d[\d\s\-]{5,}\d)", text, re.I)
    subtotal, _ = find_amount_line(lines, LABELS["subtotal"])
    tax, tax_line = find_amount_line(lines, LABELS["tax"])
    total, _ = find_amount_line(lines, LABELS["total"])
    rate = None
    if tax_line:
        r = re.search(r"(\d+(?:[.,]\d+)?)\s*%", tax_line)
        rate = parse_amount(r.group(1)) if r else None

    items = []
    for _, tables in pages:
        items = table_items(tables)
        if items:
            break
    if not items:
        items = text_items(lines)

    return {
        "vendor_name": vendor or None,
        "vendor_tax_id": re.sub(r"\s+", " ", tax_id.group(1)).strip() if tax_id else None,
        "invoice_number": num.group(1).rstrip(".") if num else None,
        "invoice_date": first_date_after(text, r"invoice\s+date|issue\s+date|date\s+of\s+issue|date\s+issued|(?<![a-z])date", day_first),
        "due_date": first_date_after(text, r"due\s+date|payment\s+due|due\s+by|(?<![a-z])due", day_first),
        "currency": currency,
        "bill_to": None,
        "subtotal": subtotal,
        "tax_amount": tax,
        "tax_rate_percent": rate,
        "total": total,
        "line_items": items,
    }


# ---------------------------------------------------------------- AI engine (Claude)

def nullable(kind, **extra):
    return {"anyOf": [{"type": kind, **extra}, {"type": "null"}]}


SCHEMA = {
    "type": "object",
    "properties": {
        "vendor_name": nullable("string"),
        "vendor_tax_id": nullable("string"),
        "invoice_number": nullable("string"),
        "invoice_date": nullable("string", format="date"),
        "due_date": nullable("string", format="date"),
        "currency": nullable("string"),
        "bill_to": nullable("string"),
        "subtotal": nullable("number"),
        "tax_amount": nullable("number"),
        "tax_rate_percent": nullable("number"),
        "total": nullable("number"),
        "line_items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "description": {"type": "string"},
                    "quantity": nullable("number"),
                    "unit_price": nullable("number"),
                    "amount": nullable("number"),
                },
                "required": ["description", "quantity", "unit_price", "amount"],
                "additionalProperties": False,
            },
        },
    },
    "required": FIELDS + ["line_items"],
    "additionalProperties": False,
}

SYSTEM = (
    "You extract data from invoices and receipts for an accounts-payable team. "
    "Copy values exactly as printed; never guess. Use null when a value is not on the document. "
    "Dates as YYYY-MM-DD. Amounts as plain numbers with a dot decimal separator, no currency symbols. "
    "currency is the ISO 4217 code (USD, EUR, GBP...); if no currency is printed, use the currency of the "
    "country in the vendor address. vendor_name is the company that issued the document. "
    "bill_to is the customer name and address on one line."
)


class ClaudeExtractor:
    def __init__(self, model=None, client=None):
        import anthropic

        self.client = client or anthropic.Anthropic()
        self.model = model or os.environ.get("CLAUDE_MODEL", DEFAULT_MODEL)
        self.input_tokens = 0
        self.output_tokens = 0

    def __call__(self, path):
        data = base64.standard_b64encode(Path(path).read_bytes()).decode("utf-8")
        suffix = Path(path).suffix.lower()
        if suffix == ".pdf":
            block = {"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": data}}
        else:
            block = {"type": "image", "source": {"type": "base64", "media_type": IMAGE_TYPES[suffix], "data": data}}
        response = self.client.messages.create(
            model=self.model,
            max_tokens=4096,
            system=SYSTEM,
            messages=[{"role": "user", "content": [block, {"type": "text", "text": "Extract this document."}]}],
            output_config={"format": {"type": "json_schema", "schema": SCHEMA}},
        )
        self.input_tokens += getattr(response.usage, "input_tokens", 0) or 0
        self.output_tokens += getattr(response.usage, "output_tokens", 0) or 0
        text = next(b.text for b in response.content if b.type == "text")
        result = json.loads(text)
        for k in ("subtotal", "tax_amount", "tax_rate_percent", "total"):
            result[k] = parse_amount(result.get(k))
        for item in result.get("line_items") or []:
            for k in ("quantity", "unit_price", "amount"):
                item[k] = parse_amount(item.get(k))
        for k in ("invoice_date", "due_date"):
            if result.get(k):
                result[k] = parse_date(result[k], day_first=False) or result[k]
        return result


# ---------------------------------------------------------------- validation

def check(inv):
    issues = []
    for k, label in [("vendor_name", "vendor"), ("invoice_number", "invoice number"),
                     ("invoice_date", "invoice date"), ("currency", "currency"), ("total", "total")]:
        if inv.get(k) in (None, ""):
            issues.append(f"missing {label}")
    sub, tax, total = inv.get("subtotal"), inv.get("tax_amount"), inv.get("total")
    if None not in (sub, tax, total) and abs(sub + tax - total) > TOL:
        issues.append(f"total {total:,.2f} != subtotal + tax {sub + tax:,.2f}")
    items = inv.get("line_items") or []
    if items and sub is not None:
        s = round(sum(i["amount"] or 0 for i in items), 2)
        if abs(s - sub) > TOL:
            issues.append(f"line items {s:,.2f} != subtotal {sub:,.2f}")
    for n, i in enumerate(items, start=1):
        if None not in (i.get("quantity"), i.get("unit_price"), i.get("amount")):
            if abs(i["quantity"] * i["unit_price"] - i["amount"]) > TOL:
                issues.append(f"line {n}: qty x price != amount")
    if inv.get("invoice_date") and inv.get("due_date") and inv["due_date"] < inv["invoice_date"]:
        issues.append("due date before invoice date")
    return issues


def norm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


# ---------------------------------------------------------------- output

HEAD = PatternFill("solid", start_color="0F172A")
REVIEW = PatternFill("solid", start_color="FDE2E1")
SKIP = PatternFill("solid", start_color="E5E7EB")


def style(ws, money_cols=(), date_cols=(), widths=None):
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = HEAD
        cell.alignment = Alignment(vertical="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Arial", bold=cell.font.bold if cell.font else False)
        for c in money_cols:
            row[c - 1].number_format = "#,##0.00"
        for c in date_cols:
            row[c - 1].number_format = "yyyy-mm-dd"
    for i, w in enumerate(widths or [], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def to_date(iso):
    try:
        return datetime.strptime(iso, "%Y-%m-%d").date() if iso else None
    except ValueError:
        return iso


def cur_of(result):
    """Currency for the sheet: '?' when a document was read but no currency was found."""
    d = result.get("data")
    if not d:
        return None
    return d.get("currency") or "?"


def write_excel(path, results):
    wb = Workbook()
    ws = wb.active
    ws.title = "Invoices"
    cols = ["File", "Status", "Issues", "Method", "Vendor", "Invoice No", "Invoice Date", "Due Date",
            "Currency", "Subtotal", "Tax", "Tax %", "Total", "Lines", "Vendor Tax ID", "Bill To"]
    ws.append(cols)
    for r in results:
        inv = r.get("data") or {}
        ws.append([r["file"], r["status"], "; ".join(r["issues"]), r["method"], inv.get("vendor_name"),
                   inv.get("invoice_number"), to_date(inv.get("invoice_date")), to_date(inv.get("due_date")),
                   cur_of(r), inv.get("subtotal"), inv.get("tax_amount"), inv.get("tax_rate_percent"),
                   inv.get("total"), len(inv.get("line_items") or []), inv.get("vendor_tax_id"), inv.get("bill_to")])
        fill = REVIEW if r["status"] == "REVIEW" else SKIP if r["status"] == "SKIPPED" else None
        if fill:
            for cell in ws[ws.max_row]:
                cell.fill = fill
    style(ws, money_cols=(10, 11, 13), date_cols=(7, 8),
          widths=[34, 10, 46, 8, 30, 15, 13, 13, 9, 12, 11, 7, 12, 7, 18, 40])
    for row in ws.iter_rows(min_row=2):
        row[11].number_format = "0.00"

    li = wb.create_sheet("Line Items")
    li.append(["File", "Vendor", "Invoice No", "#", "Description", "Qty", "Unit Price", "Amount", "Check"])
    for r in results:
        inv = r.get("data") or {}
        for n, i in enumerate(inv.get("line_items") or [], start=1):
            ok = None
            if None not in (i.get("quantity"), i.get("unit_price"), i.get("amount")):
                ok = "OK" if abs(i["quantity"] * i["unit_price"] - i["amount"]) <= TOL else "CHECK"
            li.append([r["file"], inv.get("vendor_name"), inv.get("invoice_number"), n, i.get("description"),
                       i.get("quantity"), i.get("unit_price"), i.get("amount"), ok])
    style(li, money_cols=(7, 8), widths=[34, 28, 15, 5, 40, 8, 12, 12, 8])

    sm = wb.create_sheet("Summary")
    n = ws.max_row
    sm.append(["Metric", "Value"])
    sm.append(["Documents processed", f"=COUNTA(Invoices!A2:A{n})"])
    sm.append(["OK", f'=COUNTIF(Invoices!B2:B{n},"OK")'])
    sm.append(["Needs review", f'=COUNTIF(Invoices!B2:B{n},"REVIEW")'])
    sm.append(["Skipped", f'=COUNTIF(Invoices!B2:B{n},"SKIPPED")'])
    sm.append([])
    sm.append(["Currency", "Invoices", "Total amount"])
    currencies = sorted({cur_of(r) for r in results} - {None})
    for cur in currencies:
        row = sm.max_row + 1
        sm.append([cur, f'=COUNTIF(Invoices!I2:I{n},A{row})', f'=SUMIF(Invoices!I2:I{n},A{row},Invoices!M2:M{n})'])
        sm.cell(row=row, column=3).number_format = "#,##0.00"
    sm.append([])
    sm.append(["Vendor", "Invoices", "Total amount", "Currency"])
    vendors = []
    for r in results:
        d = r.get("data") or {}
        key = (d.get("vendor_name"), cur_of(r))
        if d.get("vendor_name") and key not in vendors:
            vendors.append(key)
    for vendor, cur in vendors:
        row = sm.max_row + 1
        sm.append([vendor, f'=COUNTIFS(Invoices!E2:E{n},A{row},Invoices!I2:I{n},D{row})',
                   f'=SUMIFS(Invoices!M2:M{n},Invoices!E2:E{n},A{row},Invoices!I2:I{n},D{row})', cur])
        sm.cell(row=row, column=3).number_format = "#,##0.00"
    for row in sm.iter_rows():
        for cell in row:
            cell.font = Font(name="Arial", bold=cell.row == 1 or cell.value in ("Currency", "Vendor", "Invoices", "Total amount"))
    sm.column_dimensions["A"].width = 32
    sm.column_dimensions["B"].width = 12
    sm.column_dimensions["C"].width = 16
    sm.column_dimensions["D"].width = 10
    sm.cell(row=1, column=1).fill = HEAD
    sm.cell(row=1, column=2).fill = HEAD
    sm.cell(row=1, column=1).font = Font(name="Arial", bold=True, color="FFFFFF")
    sm.cell(row=1, column=2).font = Font(name="Arial", bold=True, color="FFFFFF")
    sm.append([])
    sm.append(["Totals are per currency; amounts in different currencies are never added together."])
    wb.move_sheet("Summary", offset=-2)
    wb.active = 0
    wb.save(path)


def write_csv(out, results):
    with open(out / "invoices.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["file", "status", "issues", "method"] + FIELDS)
        for r in results:
            d = r.get("data") or {}
            w.writerow([r["file"], r["status"], "; ".join(r["issues"]), r["method"]] + [d.get(k) for k in FIELDS])
    with open(out / "line_items.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["file", "invoice_number", "line", "description", "quantity", "unit_price", "amount"])
        for r in results:
            d = r.get("data") or {}
            for n, i in enumerate(d.get("line_items") or [], start=1):
                w.writerow([r["file"], d.get("invoice_number"), n, i.get("description"),
                            i.get("quantity"), i.get("unit_price"), i.get("amount")])


# ---------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="Extract invoice data to Excel with validation.")
    ap.add_argument("folder", nargs="?", default=str(ROOT / "samples" / "invoices"))
    ap.add_argument("--out", default=str(ROOT / "output"))
    ap.add_argument("--mode", choices=["auto", "rules", "ai"], default="auto")
    ap.add_argument("--model", default=None, help=f"Claude model (default {DEFAULT_MODEL})")
    args = ap.parse_args()

    files = sorted(p for p in Path(args.folder).iterdir()
                   if p.suffix.lower() == ".pdf" or p.suffix.lower() in IMAGE_TYPES)
    if not files:
        print("No PDF or image files found in", args.folder)
        sys.exit(1)
    out = Path(args.out)
    (out / "json").mkdir(parents=True, exist_ok=True)

    ai = None
    has_key = bool(os.environ.get("ANTHROPIC_API_KEY"))
    if args.mode == "ai" and not has_key:
        print("--mode ai needs ANTHROPIC_API_KEY to be set.")
        sys.exit(1)
    if args.mode in ("ai", "auto") and has_key:
        try:
            ai = ClaudeExtractor(args.model)
        except ImportError:
            print("Install the AI extra first:  pip install anthropic")
            sys.exit(1)

    t0 = time.perf_counter()
    results = []
    for path in files:
        result = {"file": path.name, "method": "-", "data": None, "issues": [], "status": "SKIPPED"}
        is_image = path.suffix.lower() in IMAGE_TYPES
        try:
            if args.mode != "ai" and not is_image:
                result["data"], result["method"] = extract_rules(path), "rules"
                result["issues"] = check(result["data"])
            if ai and (args.mode == "ai" or is_image or result["issues"] or result["data"] is None):
                result["data"], result["method"] = ai(path), "ai"
                result["issues"] = check(result["data"])
            if result["data"] is None:
                result["issues"] = ["image file - run with an ANTHROPIC_API_KEY to read photos and scans"]
            else:
                result["status"] = "REVIEW" if result["issues"] else "OK"
        except Exception as exc:
            result["issues"] = [f"{type(exc).__name__}: {exc}"]
            if ai and result["method"] != "ai":
                try:
                    result["data"], result["method"] = ai(path), "ai"
                    result["issues"] = check(result["data"])
                    result["status"] = "REVIEW" if result["issues"] else "OK"
                except Exception as exc2:
                    result["issues"] = [f"{type(exc2).__name__}: {exc2}"]
        results.append(result)

    seen = {}
    for r in results:
        d = r.get("data") or {}
        key = (norm(d.get("vendor_name")), norm(d.get("invoice_number")))
        if all(key):
            if key in seen:
                r["issues"].append(f"duplicate of {seen[key]}")
                r["status"] = "REVIEW"
            else:
                seen[key] = r["file"]

    for r in results:
        if r.get("data") is not None:
            payload = {"file": r["file"], "status": r["status"], "issues": r["issues"], "method": r["method"], **r["data"]}
            (out / "json" / f"{Path(r['file']).stem}.json").write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    xlsx = out / "invoices.xlsx"
    write_excel(xlsx, results)
    write_csv(out, results)

    elapsed = time.perf_counter() - t0
    width = max(len(r["file"]) for r in results)
    print(f"{'File':<{width}}  Status   Method  Issues")
    for r in results:
        print(f"{r['file']:<{width}}  {r['status']:<7}  {r['method']:<6}  {'; '.join(r['issues'])}")
    counts = {s: sum(r["status"] == s for r in results) for s in ("OK", "REVIEW", "SKIPPED")}
    print(f"\n{len(results)} documents in {elapsed:.1f} s  |  OK {counts['OK']}  |  review {counts['REVIEW']}  |  skipped {counts['SKIPPED']}")
    if ai:
        print(f"Claude ({ai.model}) tokens: {ai.input_tokens:,} in / {ai.output_tokens:,} out")
    elif not has_key:
        print("AI mode is off (no ANTHROPIC_API_KEY). Photos and scanned PDFs are skipped.")
    print(f"Excel -> {xlsx}\nCSV   -> {out / 'invoices.csv'}, {out / 'line_items.csv'}\nJSON  -> {out / 'json'}")


if __name__ == "__main__":
    main()
