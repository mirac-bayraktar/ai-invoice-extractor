# AI Invoice & Receipt Extractor → Excel

Turn a folder of invoices (PDFs from different vendors, even phone photos of receipts) into one clean, **validated** Excel file. You get one row per invoice, one row per line item, totals per vendor and currency, and a red flag on anything that doesn't add up.

![Before and after](docs/preview.png)

**Sample run (no API key):** 11 documents in 0.1 s. Four vendors, four layouts and three currencies (USD, GBP, EUR, with formats like `1.234,56 €` and `12.11.2026`) were read correctly. **Two problems were caught automatically:** an invoice whose total is $10 higher than subtotal + tax, and the same invoice sent twice. The phone photo is waiting for AI mode.

## How it works

| engine | when | cost |
|---|---|---|
| **Rules** | PDFs with a text layer: label patterns, table detection, smart number/date parsing | free, offline |
| **AI (Claude)** | photos, scans, unusual layouts, or any file whose rules result fails a check | typically a fraction of a cent per document |

`--mode auto` (default) tries the free engine first and calls Claude only when needed. Claude returns JSON that **must match a fixed schema** (structured outputs), so there is no free-text parsing.

Every document, whichever engine read it, goes through the same checks:

- required fields present (vendor, invoice number, date, total)
- `subtotal + tax = total`
- line items add up to the subtotal; `qty × unit price = amount` on every line
- due date not before invoice date
- **duplicate detection** (same vendor + invoice number)

## Output

```
output/
├── invoices.xlsx      Summary (formulas) · Invoices · Line Items. Rows needing review are highlighted
├── invoices.csv       ready to import into QuickBooks / Xero / Sheets
├── line_items.csv
└── json/<file>.json   one JSON per document, with status and issues
```

Sample results are in [`output_example/`](output_example).

## Quick start

```bash
pip install -r requirements.txt
python extract_invoices.py samples/invoices                 # rules only, no key needed
```

With AI (photos, scans, any layout):

```bash
export ANTHROPIC_API_KEY=sk-ant-...        # Windows: set ANTHROPIC_API_KEY=sk-ant-...
python extract_invoices.py samples/invoices                 # auto: rules first, Claude when needed
python extract_invoices.py inbox/ --mode ai                 # always use Claude
python extract_invoices.py inbox/ --model claude-sonnet-5-5 # pick another model
```

On Windows: `run_demo.bat` (no key) or `run_with_ai.bat` (asks for the key).

Tests (the AI test uses a mocked API, so it needs no key): `python -m pytest tests`

## Easy to extend

- Read straight from an email inbox (IMAP/Gmail) or a Google Drive folder
- Push rows to Google Sheets, Airtable, QuickBooks or Xero instead of Excel
- Add your own fields (PO number, cost center, project code) to `SCHEMA`
- Approval step: send only "REVIEW" rows to a person via email or Slack

## Tech

Python · pdfplumber · openpyxl · Anthropic Claude API (structured outputs, PDF and image input).

All sample documents (vendors, people, numbers, IDs) are fictional.

---

Need this connected to your inbox and accounting software? **[Upwork profile](https://www.upwork.com/freelancers/miracautomation)**
