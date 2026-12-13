"""Read-only AP checks on a single USD purchasing batch."""

import csv
import re
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
SCHEMAS = {
    "purchase_orders": "supplier po sku qty price",
    "goods_receipts": "supplier po sku grn qty",
    "supplier_invoices": "supplier invoice line po sku qty price",
}
LABELS = {
    "PRICE_VARIANCE": "Price variance",
    "OVER_BILLED": "Quantity over-billed",
    "MISSING_GRN": "Missing GRN",
    "DUPLICATE_INVOICE": "Duplicate invoice",
    "UNKNOWN_PO": "Unknown PO",
    "UNKNOWN_SKU": "Unknown SKU",
}


def read(folder, name):
    with (folder / (name + ".csv")).open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f, strict=True)
        if reader.fieldnames != SCHEMAS[name].split():
            raise ValueError(f"{name}: invalid columns")
        for n, row in enumerate(reader, 2):
            for field, value in row.items():
                pattern = {
                    "qty": r"[1-9][0-9]{0,8}",
                    "price": r"(0|[1-9][0-9]{0,8})(\.[0-9]{1,2})?",
                }.get(field, r"[A-Za-z0-9][A-Za-z0-9 ._/-]{0,79}")
                if (
                    not field
                    or not value
                    or not re.fullmatch(pattern, value)
                    or value != value.strip()
                ):
                    raise ValueError(f"{name} record {n}: invalid {field}")
            row["qty"] = int(row["qty"])
            if "price" in row:
                row["price"] = Decimal(row["price"])
            yield n, row


def key(r):
    return r["supplier"], r["po"], r["sku"]


def match(folder):
    orders = {}
    for n, r in read(folder, "purchase_orders"):
        k = key(r)
        if k in orders:
            raise ValueError("Duplicate PO line")
        orders[k] = (n, r)
    known = {k[:2] for k in orders}
    received = defaultdict(int)
    receipts = defaultdict(list)
    for n, r in read(folder, "goods_receipts"):
        k = key(r)
        if k not in orders or r["grn"] in receipts[k]:
            raise ValueError(f"Invalid GRN record {n}")
        received[k] += r["qty"]
        receipts[k].append(r["grn"])
    seen = {}
    billed = defaultdict(int)
    results = []
    for n, r in read(folder, "supplier_invoices"):
        k = key(r)
        ref = (r["supplier"], r["invoice"], r["line"])
        issues = {}
        po_row, po = orders.get(k, (None, {}))
        before = billed[k]
        if ref in seen:
            issues["DUPLICATE_INVOICE"] = (
                f"Same supplier, invoice and line as record {seen[ref]}. Excluded from totals."
            )
        else:
            seen[ref] = n
            if k not in orders:
                if k[:2] in known:
                    issues["UNKNOWN_SKU"] = "Item absent from this purchase order."
                else:
                    issues["UNKNOWN_PO"] = "No order for this supplier and PO."
            else:
                billed[k] += r["qty"]
                if r["price"] > po["price"]:
                    issues["PRICE_VARIANCE"] = (
                        f"Unit price exceeds PO by USD {r['price'] - po['price']:.2f}."
                    )
                if not received[k]:
                    issues["MISSING_GRN"] = "No receipt for this order line."
                elif billed[k] > min(received[k], po["qty"]):
                    issues["OVER_BILLED"] = (
                        f"{before} prior + {r['qty']} current exceeds the approved limit of {min(received[k], po['qty'])}."
                    )
        results.append(
            dict(
                **r,
                record=n,
                po_row=po_row,
                ordered=po.get("qty"),
                unit=po.get("price"),
                grns=", ".join(receipts[k]),
                received=received[k] if po else None,
                prior=before,
                issues=issues,
            )
        )
    return results


def report(rows, path):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    errors = wb.create_sheet("Exceptions")
    counts = Counter(code for r in rows for code in r["issues"])
    matched = sum(not r["issues"] for r in rows)

    def setup(sheet, title, headers, widths):
        sheet.sheet_view.showGridLines = False
        sheet.merge_cells(
            start_row=2, start_column=1, end_row=2, end_column=len(headers)
        )
        sheet["A2"] = title
        sheet.row_dimensions[2].height = 32
        sheet.append(headers)
        for i, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(i)].width = width
        sheet.freeze_panes = "B4"

    setup(
        summary,
        "Accounts payable   /   Three-way match",
        ["Measure", "Count", "Counting rule"],
        [28, 13, 64],
    )
    for metric in [
        ("Invoice lines", len(rows), "Includes repeated lines"),
        ("Matched", matched, "No exceptions"),
        ("Review", len(rows) - matched, "Distinct flagged records"),
        ("Exceptions", sum(counts.values()), "One line can trigger multiple checks"),
    ]:
        summary.append(metric)
    for code, label in LABELS.items():
        summary.append([label, counts[code], code])
    setup(
        errors,
        "Review queue   /   Invoice records and supporting evidence",
        [
            "Invoice",
            "Line",
            "Supplier",
            "Exception",
            "Finding",
            "CSV record",
            "PO",
            "SKU",
            "PO record",
            "GRN IDs",
            "Ordered",
            "Received",
            "Prior billed",
            "Invoice qty",
            "PO USD",
            "Invoice USD",
        ],
        [16, 9, 20, 26, 53, 14, 16, 16, 14, 25, 13, 13, 14, 14, 14, 16],
    )
    for r in rows:
        for code, reason in r["issues"].items():
            errors.append(
                [
                    r["invoice"],
                    r["line"],
                    r["supplier"],
                    LABELS[code],
                    reason,
                    r["record"],
                    r["po"],
                    r["sku"],
                    r["po_row"],
                    r["grns"],
                    r["ordered"],
                    r["received"],
                    r["prior"],
                    r["qty"],
                    r["unit"],
                    r["price"],
                ]
            )
    errors.auto_filter.ref = f"A3:P{errors.max_row}"
    palette = dict(
        zip(
            LABELS.values(),
            ["FFE7BE", "FFD9CE", "E6DEFF", "F9DCE6", "CFE8FF", "DCE4F4"],
            strict=True,
        )
    )
    for sheet in wb:
        for i, cells in enumerate(sheet.iter_rows(min_row=2), 2):
            if i > 2:
                sheet.row_dimensions[i].height = 42 if sheet == errors and i > 3 else 24
            for c in cells:
                shade = (
                    "14344A"
                    if i <= 3
                    else palette.get(c.value, "EFF5F7" if i % 2 else "FFFFFF")
                )
                c.fill = PatternFill("solid", fgColor=shade)
                c.font = Font(
                    name="Helvetica Neue",
                    size=14 if i == 2 else 10,
                    bold=i <= 3 or c.value in palette,
                    color="FFFFFF" if i <= 3 else "14344A",
                )
                c.alignment = Alignment(vertical="center", wrap_text=True)
                if i > 3 and c.column >= 15:
                    c.number_format = '"$"#,##0.00'
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


if __name__ == "__main__":
    data = match(ROOT / "samples")
    report(data, ROOT / "out/three_way_match.xlsx")
    print(len(data), "lines,", sum(bool(r["issues"]) for r in data), "to review")
