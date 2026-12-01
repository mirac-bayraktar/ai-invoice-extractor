"""Checks for the extractor. Run:  python -m pytest tests  (or: python tests/test_extract.py)

The AI test does not call the real API: a mock HTTP transport checks the
request Claude would receive and returns a canned answer.
"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import extract_invoices as ex  # noqa: E402

SAMPLES = ROOT / "samples" / "invoices"


def test_parse_amount():
    assert ex.parse_amount("$1,234.56") == 1234.56
    assert ex.parse_amount("1.234,56 €") == 1234.56
    assert ex.parse_amount("£87.20") == 87.2
    assert ex.parse_amount("399.60 USD") == 399.6
    assert ex.parse_amount("12") == 12.0


def test_parse_date():
    assert ex.parse_date("11/03/2026") == "2026-11-03"
    assert ex.parse_date("11/03/2026", day_first=True) == "2026-03-11"
    assert ex.parse_date("25/03/2026") == "2026-03-25"
    assert ex.parse_date("Issue date: 09 Nov 2026 Brightline") == "2026-11-09"
    assert ex.parse_date("12.11.2026 1200 Example Blvd") == "2026-11-12"
    assert ex.parse_date("November 18, 2026") == "2026-11-18"


def test_rules_engine_reads_all_layouts():
    expected = {
        "northline_NIS-10421.pdf": ("NIS-10421", "2026-11-03", "USD", 223.32, 4),
        "clearwater_CWE-2026-118.pdf": ("CWE-2026-118", "2026-11-09", "GBP", 523.2, 3),
        "brandt_RE-2026-0457.pdf": ("RE-2026-0457", "2026-11-12", "EUR", 4004.35, 3),
        "peak-hvac_PHS-7781.pdf": ("PHS-7781", "2026-11-18", "USD", 399.6, 3),
    }
    for name, (number, day, cur, total, lines) in expected.items():
        d = ex.extract_rules(SAMPLES / name)
        assert (d["invoice_number"], d["invoice_date"], d["currency"], d["total"], len(d["line_items"])) == \
            (number, day, cur, total, lines), name
        assert ex.check(d) == [], name


def test_checks_catch_errors():
    d = ex.extract_rules(SAMPLES / "northline_NIS-10452.pdf")
    assert any("subtotal + tax" in i for i in ex.check(d))


def test_ai_request_and_parsing():
    import anthropic
    import httpx2

    canned = {
        "vendor_name": "Quick Hardware #12", "vendor_tax_id": None, "invoice_number": "0012-88315",
        "invoice_date": "2026-11-21", "due_date": None, "currency": "USD", "bill_to": None,
        "subtotal": 31.85, "tax_amount": 2.77, "tax_rate_percent": 8.7, "total": 34.62,
        "line_items": [
            {"description": "PVC elbow 3/4in", "quantity": 6, "unit_price": 1.29, "amount": 7.74},
            {"description": "Pipe cement 8oz", "quantity": 1, "unit_price": 7.49, "amount": 7.49},
            {"description": "Teflon tape", "quantity": 2, "unit_price": 1.99, "amount": 3.98},
            {"description": "Hose clamp 2in", "quantity": 4, "unit_price": 2.15, "amount": 8.6},
        ],
    }
    seen = {}

    def handler(request):
        body = json.loads(request.content)
        seen.update(body)
        return httpx2.Response(200, json={
            "id": "msg_test", "type": "message", "role": "assistant", "model": body["model"],
            "content": [{"type": "text", "text": json.dumps(canned)}],
            "stop_reason": "end_turn", "stop_sequence": None,
            "usage": {"input_tokens": 1200, "output_tokens": 250},
        })

    client = anthropic.Anthropic(api_key="test-key", http_client=httpx2.Client(transport=httpx2.MockTransport(handler)))
    ai = ex.ClaudeExtractor(model="claude-haiku-5-5", client=client)
    result = ai(SAMPLES / "receipt_photo_quick-hardware.jpg")

    block = seen["messages"][0]["content"][0]
    assert block["type"] == "image" and block["source"]["media_type"] == "image/jpeg"
    assert seen["output_config"]["format"]["type"] == "json_schema"
    assert seen["model"] == "claude-haiku-5-5"
    assert result["total"] == 34.62 and len(result["line_items"]) == 4
    assert ai.input_tokens == 1200

    ai(SAMPLES / "brandt_RE-2026-0457.pdf")
    assert seen["messages"][0]["content"][0]["type"] == "document"


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok ", name)
