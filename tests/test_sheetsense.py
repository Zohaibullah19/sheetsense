import io
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from sheetsense.core import (analyse, cleaned_csv, detect_header, parse_date,
                             parse_number, read_csv_bytes, read_xlsx_bytes,
                             report_xlsx, sample_rows)
from sheetsense.app import app


def test_parse_number_currency_and_units():
    assert parse_number("Rs. 1,450") == 1450
    assert parse_number("$99.50") == 99.50
    assert parse_number("40 pcs") == 40
    assert parse_number("(250)") == -250
    assert parse_number("") is None
    assert parse_number("n/a") is None


def test_parse_date_formats():
    assert parse_date("2026-10-03").isoformat() == "2026-10-03"
    assert parse_date("04/10/2026").isoformat() == "2026-10-04"
    assert parse_date("12 Oct 2026").isoformat() == "2026-10-12"
    assert parse_date("not-a-date") is None


def test_header_detection_skips_title_rows():
    idx, mapping = detect_header(sample_rows())
    assert idx == 3
    assert mapping["product"] == 1 and mapping["revenue"] == 5


def test_sample_cleaning_counts():
    result = analyse(sample_rows())
    q = result["quality"]
    assert q["duplicate_rows_removed"] == 1
    assert q["blank_rows_skipped"] == 2
    assert q["total_rows_skipped"] == 1
    assert q["unreadable_dates"] == 1
    assert result["summary"]["orders"] == 21


def test_revenue_calculated_from_qty_times_price():
    rows = [["Date", "Product", "Qty", "Price"],
            ["2026-01-01", "Widget", 3, "Rs. 200"]]
    result = analyse(rows)
    assert result["records"][0]["revenue"] == 600
    assert result["quality"]["revenue_calculated"] == 1


def test_summary_aggregations():
    s = analyse(sample_rows())["summary"]
    assert s["total_revenue"] > 0
    assert s["top_products"][0]["revenue"] >= s["top_products"][-1]["revenue"]
    assert s["best_month"]["month"] in {"2026-10", "2026-11", "2026-12"}
    assert abs(sum(c["share"] for c in s["by_category"]) - 100) < 0.5


def test_csv_roundtrip_and_semicolons():
    rows = read_csv_bytes("Date;Product;Qty;Price\n2026-01-02;Gadget;2;500\n".encode())
    assert analyse(rows)["summary"]["total_revenue"] == 1000


def test_cleaned_csv_output():
    result = analyse(sample_rows())
    text = cleaned_csv(result["records"]).decode()
    assert text.splitlines()[0].startswith("date,product,category")
    assert len(text.splitlines()) == 22


def test_report_xlsx_is_readable():
    result = analyse(sample_rows())
    rows = read_xlsx_bytes(report_xlsx(result))
    assert rows[0] == ["Metric", "Value"]
    assert rows[1][0] == "Total revenue"


def test_bad_sheet_raises():
    try:
        analyse([["hello", "world"], ["foo", "bar"]])
        assert False, "expected ValueError"
    except ValueError:
        pass


def test_api_sample_and_downloads():
    client = app.test_client()
    assert client.get("/health").json == {"status": "ok"}
    res = client.post("/api/analyse", data={"sample": "1"})
    assert res.status_code == 200
    token = res.json["token"]
    assert client.get(f"/api/download/{token}/csv").status_code == 200
    xlsx = client.get(f"/api/download/{token}/xlsx")
    assert xlsx.status_code == 200 and xlsx.data[:2] == b"PK"
    assert client.get("/api/download/nope/csv").status_code == 404


def test_api_rejects_wrong_extension():
    client = app.test_client()
    res = client.post("/api/analyse",
                      data={"file": (io.BytesIO(b"x"), "notes.pdf")},
                      content_type="multipart/form-data")
    assert res.status_code == 400
