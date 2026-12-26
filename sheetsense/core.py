"""SheetSense core: turn a messy sales spreadsheet into a clean summary.

Pure standard library + openpyxl (xlsx read/write). No network, no secrets.
Files are processed in memory; nothing is written to disk by this module.
"""
from __future__ import annotations

import csv
import io
import re
from collections import Counter, defaultdict
from datetime import datetime

ALIASES = {
    "date": {"date", "order date", "sale date", "day", "order_date", "sold on"},
    "product": {"product", "item", "product name", "item name", "name", "sku", "description"},
    "category": {"category", "type", "group", "department", "cat"},
    "quantity": {"quantity", "qty", "units", "units sold", "count", "qty sold"},
    "unit_price": {"unit price", "price", "rate", "unit_price", "price per unit", "mrp"},
    "revenue": {"revenue", "total", "amount", "sales", "total amount", "line total", "net sales"},
    "region": {"region", "city", "area", "location", "branch", "store"},
    "customer": {"customer", "client", "buyer", "customer name"},
}
DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%d %b %Y",
                "%d %B %Y", "%Y/%m/%d", "%d.%m.%Y", "%b %d, %Y", "%Y-%m-%d %H:%M:%S")


def _norm_header(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip().lower()).strip(" :*")


def detect_header(rows):
    """Return (header_index, {field: col_index}) for the most header-like row."""
    best = None
    for i, row in enumerate(rows[:12]):
        mapping = {}
        for j, cell in enumerate(row):
            name = _norm_header(cell)
            for field, names in ALIASES.items():
                if name in names and field not in mapping:
                    mapping[field] = j
        score = len(mapping) + (2 if "product" in mapping else 0) + \
            (2 if ("revenue" in mapping or "unit_price" in mapping) else 0)
        if best is None or score > best[0]:
            best = (score, i, mapping)
    if best is None or best[0] < 3 or "product" not in best[2]:
        raise ValueError("Could not find a header row with a product/item column. "
                         "Expected columns like Date, Product, Quantity, Price, Total.")
    return best[1], best[2]


def parse_number(value):
    """Parse 'Rs. 1,250.50', '$99', '(40)', '12 pcs' -> float, or None."""
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    negative = text.startswith("(") and text.endswith(")")
    text = re.sub(r"(?i)(?:\brs\.|\b(?:rs|pkr|usd|eur|gbp|pcs?|units?|qty)\b)", "", text)
    text = text.replace(",", "").replace("$", "").replace("€", "").replace("£", "")
    text = text.strip(" ()")
    if not text or text in {"-", "--", "n/a", "na", "none"}:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return -number if negative else number


def parse_date(value):
    """Parse common date spellings -> date, or None."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    text = str(value).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _cell(row, mapping, field):
    idx = mapping.get(field)
    return row[idx] if idx is not None and idx < len(row) else None


def clean_rows(rows):
    """Clean raw rows (list of lists) -> (records, quality dict)."""
    header_idx, mapping = detect_header(rows)
    quality = Counter()
    quality["rows_above_header"] = header_idx
    records, seen = [], set()
    for row in rows[header_idx + 1:]:
        if not row or all(c is None or str(c).strip() == "" for c in row):
            quality["blank_rows_skipped"] += 1
            continue
        product = str(_cell(row, mapping, "product") or "").strip()
        if not product:
            quality["rows_without_product_skipped"] += 1
            continue
        if product.lower() in {"total", "grand total", "subtotal", "sum"}:
            quality["total_rows_skipped"] += 1
            continue
        key = tuple(str(c).strip().lower() for c in row)
        if key in seen:
            quality["duplicate_rows_removed"] += 1
            continue
        seen.add(key)
        quantity = parse_number(_cell(row, mapping, "quantity"))
        if quantity is None:
            quantity = 1.0
            quality["missing_quantity_defaulted"] += 1
        unit_price = parse_number(_cell(row, mapping, "unit_price"))
        revenue = parse_number(_cell(row, mapping, "revenue"))
        if revenue is None and unit_price is not None:
            revenue = quantity * unit_price
            quality["revenue_calculated"] += 1
        if revenue is None:
            quality["rows_without_revenue_skipped"] += 1
            continue
        if unit_price is None and quantity:
            unit_price = revenue / quantity
        date = parse_date(_cell(row, mapping, "date"))
        if _cell(row, mapping, "date") not in (None, "") and date is None:
            quality["unreadable_dates"] += 1
        category = str(_cell(row, mapping, "category") or "").strip().title()
        if not category:
            category = "Uncategorised"
            quality["missing_category_filled"] += 1
        records.append({
            "date": date.isoformat() if date else "",
            "product": re.sub(r"\s+", " ", product).title(),
            "category": category,
            "quantity": quantity,
            "unit_price": round(unit_price, 2) if unit_price is not None else None,
            "revenue": round(revenue, 2),
            "region": str(_cell(row, mapping, "region") or "").strip().title(),
            "customer": str(_cell(row, mapping, "customer") or "").strip(),
        })
    if not records:
        raise ValueError("No usable sales rows found below the header.")
    return records, dict(quality)


def summarise(records):
    total_revenue = round(sum(r["revenue"] for r in records), 2)
    total_units = sum(r["quantity"] for r in records)
    dates = sorted(r["date"] for r in records if r["date"])

    def group(field):
        agg = defaultdict(lambda: {"revenue": 0.0, "units": 0.0, "orders": 0})
        for r in records:
            key = r[field] or "Unknown"
            agg[key]["revenue"] += r["revenue"]
            agg[key]["units"] += r["quantity"]
            agg[key]["orders"] += 1
        out = [{"name": k, "revenue": round(v["revenue"], 2),
                "units": v["units"], "orders": v["orders"],
                "share": round(100 * v["revenue"] / total_revenue, 1) if total_revenue else 0}
               for k, v in agg.items()]
        return sorted(out, key=lambda x: -x["revenue"])

    by_month = defaultdict(float)
    for r in records:
        if r["date"]:
            by_month[r["date"][:7]] += r["revenue"]
    months = [{"month": m, "revenue": round(v, 2)} for m, v in sorted(by_month.items())]
    best_month = max(months, key=lambda x: x["revenue"]) if months else None
    return {
        "total_revenue": total_revenue,
        "orders": len(records),
        "units_sold": total_units,
        "avg_order_value": round(total_revenue / len(records), 2),
        "products": len({r["product"] for r in records}),
        "categories": len({r["category"] for r in records}),
        "date_from": dates[0] if dates else "",
        "date_to": dates[-1] if dates else "",
        "top_products": group("product")[:8],
        "by_category": group("category"),
        "by_region": group("region")[:6] if any(r["region"] for r in records) else [],
        "by_month": months,
        "best_month": best_month,
    }


def analyse(rows):
    records, quality = clean_rows(rows)
    return {"records": records, "quality": quality, "summary": summarise(records)}


def read_csv_bytes(data: bytes):
    text = data.decode("utf-8-sig", errors="replace")
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    return [row for row in csv.reader(io.StringIO(text), dialect)]


def read_xlsx_bytes(data: bytes):
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    ws = wb.active
    return [list(row) for row in ws.iter_rows(values_only=True)]


def cleaned_csv(records) -> bytes:
    buf = io.StringIO()
    fields = ["date", "product", "category", "quantity", "unit_price", "revenue", "region", "customer"]
    writer = csv.DictWriter(buf, fieldnames=fields)
    writer.writeheader()
    writer.writerows(records)
    return buf.getvalue().encode("utf-8")


def report_xlsx(result) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    s, records = result["summary"], result["records"]
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="0F766E")
    head_font = Font(bold=True, color="FFFFFF")

    def sheet(title, headers, rows, widths):
        ws = wb.create_sheet(title) if wb.sheetnames != ["Sheet"] or title != "Summary" else wb.active
        ws.title = title
        ws.append(headers)
        for cell in ws[1]:
            cell.fill, cell.font = head_fill, head_font
        for row in rows:
            ws.append(row)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        return ws

    sheet("Summary", ["Metric", "Value"], [
        ["Total revenue", s["total_revenue"]], ["Orders (rows)", s["orders"]],
        ["Units sold", s["units_sold"]], ["Average order value", s["avg_order_value"]],
        ["Products", s["products"]], ["Categories", s["categories"]],
        ["Date from", s["date_from"]], ["Date to", s["date_to"]],
    ], [26, 20])
    sheet("Top Products", ["Product", "Revenue", "Units", "Orders", "Share %"],
          [[p["name"], p["revenue"], p["units"], p["orders"], p["share"]] for p in s["top_products"]],
          [34, 16, 10, 10, 10])
    sheet("By Category", ["Category", "Revenue", "Units", "Orders", "Share %"],
          [[p["name"], p["revenue"], p["units"], p["orders"], p["share"]] for p in s["by_category"]],
          [30, 16, 10, 10, 10])
    sheet("By Month", ["Month", "Revenue"],
          [[m["month"], m["revenue"]] for m in s["by_month"]], [16, 16])
    sheet("Cleaned Data", ["Date", "Product", "Category", "Quantity", "Unit Price", "Revenue", "Region", "Customer"],
          [[r["date"], r["product"], r["category"], r["quantity"], r["unit_price"],
            r["revenue"], r["region"], r["customer"]] for r in records],
          [13, 30, 18, 10, 12, 14, 16, 20])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def sample_rows():
    """A deliberately messy demo sheet: title rows, mixed formats, dupes, blanks."""
    rows = [["ZS Traders — Sales Export (do not edit)"], ["Generated by old POS"], [],
            ["Order Date", "Product Name", "Category", "Qty", "Price", "Total", "City"]]
    data = [
        ("2026-10-03", "wireless mouse", "Electronics", "12", "Rs. 1,450", "", "Lahore"),
        ("04/10/2026", "Wireless Mouse", "electronics", 8, 1450, 11600, "Karachi"),
        ("2026-10-05", "USB-C Cable", "Electronics", "40 pcs", "Rs. 650", "", "Lahore"),
        ("12 Oct 2026", "Notebook A5", "Stationery", 60, 220, 13200, "Peshawar"),
        ("2026-10-14", "Gel Pen (Blue)", "Stationery", "120", "Rs. 90", "", "Peshawar"),
        ("2026-10-18", "Desk Lamp", "", 6, 3200, 19200, "Islamabad"),
        ("2026-10-21", "Wireless Mouse", "Electronics", 15, 1450, "", "Lahore"),
        ("2026-10-25", "Mechanical Keyboard", "Electronics", 4, "Rs. 8,900", 35600, "Karachi"),
        ("2026-11-02", "Notebook A5", "Stationery", 45, 220, "", "Lahore"),
        ("03/11/2026", "USB-C Cable", "Electronics", 55, 650, 35750, "Islamabad"),
        ("2026-11-07", "Water Bottle 1L", "Home", 30, "Rs. 850", "", "Peshawar"),
        ("2026-11-11", "Desk Lamp", "Home", 9, 3200, 28800, "Lahore"),
        ("2026-11-15", "Wireless Mouse", "Electronics", 20, 1450, 29000, "Karachi"),
        ("2026-11-19", "Gel Pen (Blue)", "Stationery", 200, 90, "", "Lahore"),
        ("2026-11-23", "Mechanical Keyboard", "Electronics", 7, 8900, 62300, "Islamabad"),
        ("2026-12-01", "Notebook A5", "Stationery", 80, 220, 17600, "Peshawar"),
        ("2026-12-04", "Water Bottle 1L", "Home", 42, 850, "", "Karachi"),
        ("2026-12-08", "USB-C Cable", "Electronics", 70, 650, 45500, "Lahore"),
        ("2026-12-12", "Wireless Mouse", "Electronics", 25, 1450, "", "Islamabad"),
        ("2026-12-16", "Desk Lamp", "Home", 11, 3200, 35200, "Peshawar"),
    ]
    rows += [list(d) for d in data]
    rows.append(list(data[2]))            # exact duplicate
    rows.append([])                        # blank row
    rows.append(["", "", "", "", "", "", ""])  # blank row
    rows.append(["", "TOTAL", "", "", "", 999999, ""])  # total row to skip
    rows.append(["not-a-date", "Sticky Notes", "Stationery", 25, 140, "", "Lahore"])
    return rows
