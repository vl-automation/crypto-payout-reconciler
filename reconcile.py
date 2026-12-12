"""Offline comparison of two normalized CSV exports."""

import argparse
import csv
import re
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

FIELDS = ["tx_hash", "event_index", "network", "token", "recipient", "amount", "fee"]
CHECKS = [
    "NETWORK_MISMATCH",
    "TOKEN_MISMATCH",
    "RECIPIENT_MISMATCH",
    "AMOUNT_MISMATCH",
    "FEE_MISMATCH",
]
COLORS = {
    "MATCHED": "D0F5E2",
    "AMOUNT_MISMATCH": "FFE5BC",
    "FEE_MISMATCH": "FFEFAD",
    "NETWORK_MISMATCH": "DCEBFF",
    "DUPLICATE_TX": "FFD8DA",
    "MISSING_ONCHAIN": "EADFFF",
    "UNEXPECTED_TX": "CDEFF4",
    "TOKEN_MISMATCH": "FFDDEC",
    "RECIPIENT_MISMATCH": "E1E6F2",
}


def read(path):
    with Path(path).open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f, strict=True)
        if reader.fieldnames not in (FIELDS, [k for k in FIELDS if k != "event_index"]):
            raise ValueError("Invalid CSV columns")
        rows = []
        for r in reader:
            if None in r or any(
                not v or v != v.strip() or len(v) > 256
                for k, v in r.items()
                if k != "event_index"
            ):
                raise ValueError(f"Invalid record {reader.line_num}")
            if r["network"] not in ("TRC-20", "Base", "Arbitrum", "Solana") or r[
                "token"
            ] not in ("USDT", "USDC"):
                raise ValueError("Unsupported network or token")
            idx = r.get("event_index", "")
            if idx is None or (idx and not re.fullmatch(r"0|[1-9][0-9]{0,8}", idx)):
                raise ValueError("Invalid event index")
            r["event_index"] = idx
            for k in ("amount", "fee"):
                if not re.fullmatch(r"(?:0|[1-9][0-9]{0,7})(?:\.[0-9]{1,6})?", r[k]):
                    raise ValueError("Invalid decimal")
                r[k] = Decimal(r[k])
            if r["amount"] == 0:
                raise ValueError("Zero payout")
            r["line"] = reader.line_num
            rows.append(r)
        return rows


def reconcile(left, right):
    groups = defaultdict(lambda: [[], []])
    for side, rows in enumerate((left, right)):
        for r in rows:
            groups[r["tx_hash"]][side].append(r)
    for tx, (a, b) in groups.items():
        indexed = all(r["event_index"] for r in a + b)
        keys = dict.fromkeys(r["event_index"] for r in a + b) if indexed else [""]
        for key in keys:
            x, y = (
                [r for r in side if not indexed or r["event_index"] == key]
                for side in (a, b)
            )
            if max(len(x), len(y)) > 1:
                for r in x:
                    yield record(tx, r, None, "DUPLICATE_TX")
                for r in y:
                    yield record(tx, None, r, "DUPLICATE_TX")
            elif not x:
                yield record(tx, None, y[0], "UNEXPECTED_TX")
            elif not y:
                yield record(tx, x[0], None, "MISSING_ONCHAIN")
            else:
                issues = [
                    label
                    for field, label in zip(FIELDS[2:], CHECKS, strict=True)
                    if x[0][field] != y[0][field]
                ]
                yield record(tx, x[0], y[0], ", ".join(issues) or "MATCHED")


def record(tx, a, b, status):
    a, b = a or {}, b or {}

    def delta(k):
        return b[k] - a[k] if a and b and a["token"] == b["token"] else None

    return [
        tx,
        a.get("event_index") or None,
        b.get("event_index") or None,
        status,
        a.get("amount"),
        b.get("amount"),
        delta("amount"),
        a.get("fee"),
        b.get("fee"),
        delta("fee"),
        *[
            row.get(k)
            for k in ("network", "token", "recipient", "line")
            for row in (a, b)
        ],
    ]


HEAD = [
    "Transaction",
    "Req. index",
    "Chain index",
    "Status",
    "Requested",
    "Received",
    "Amount delta",
    "Fee expected",
    "Fee actual",
    "Fee delta",
    "Req. network",
    "Chain network",
    "Req. token",
    "Chain token",
    "Req. recipient",
    "Chain recipient",
    "Request line",
    "Transfer line",
]


def sheet(wb, name, headers, rows, widths):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5" if name == "Summary" else "B5"
    ws.merge_cells("A2:D2")
    ws["A2"] = "Payout validation   /   " + name
    ws["A2"].font = Font(name="Calibri", size=14, bold=True, color="14344A")
    ws.row_dimensions[2].height = 28
    ws.append([])
    ws.append(headers)
    for row in rows:
        ws.append(row)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for cells in ws.iter_rows(min_row=4):
        n = cells[0].row
        ws.row_dimensions[n].height = 24
        for c in cells:
            if isinstance(c.value, str):
                c.data_type = "s"
            is_status = n > 4 and c.column == (1 if name == "Summary" else 4)
            bg = "14344A" if n == 4 else ("EFF5F8" if n % 2 else "FFFFFF")
            if is_status and c.value:
                bg = COLORS.get(c.value.split(",")[0], bg)
            c.fill = PatternFill("solid", fgColor=bg)
            c.font = Font(
                name="Calibri",
                size=10,
                bold=n == 4 or is_status,
                color="FFFFFF" if n == 4 else "14344A",
            )
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if n > 4 and len(str(c.value)) > widths[c.column - 1] - 2:
                ws.row_dimensions[n].height = max(
                    ws.row_dimensions[n].height,
                    18 * (1 + len(str(c.value)) // (widths[c.column - 1] - 3)),
                )
            if name != "Summary" and 5 <= c.column <= 10:
                c.number_format = "0.00####"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{ws.max_row}"


def build(left, right, out):
    a, b = read(left), read(right)
    if not a and not b:
        raise ValueError("No data")
    rows = list(reconcile(a, b))
    errors = [r for r in rows if r[3] != "MATCHED"]
    totals = Counter(v for r in rows for v in r[3].split(", "))
    summary = [
        [s, totals[s], k, v]
        for s, (k, v) in zip(
            COLORS,
            [
                ("Request rows", len(a)),
                ("Transfer rows", len(b)),
                ("Report rows", len(rows)),
                ("Exception rows", len(errors)),
                ("Matched pairs", len(rows) - len(errors)),
                ("Delta basis", "Actual minus expected"),
                ("Fees", "Separate from amount"),
                ("Multiple flags", "Counted per status"),
                ("Duplicate rows", "Shown per input line"),
            ],
            strict=True,
        )
    ]
    wb = Workbook()
    wb.remove(wb.active)
    sheet(
        wb, "Summary", ["Status", "Rows", "Measure", "Value"], summary, [31, 14, 25, 34]
    )
    for name, data in (("Reconciliation", rows), ("Exceptions", errors)):
        sheet(
            wb,
            name,
            HEAD,
            data,
            [28, 14, 15, 32, 17, 17, 17, 17, 17, 16, 18, 18, 15, 15, 28, 28, 16, 16],
        )
    path = Path(out)
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Expected .xlsx")
    path.parent.mkdir(exist_ok=True, parents=True)
    wb.save(path)
    saved = load_workbook(path)
    for ws, data in zip(saved, [summary, rows, errors], strict=True):
        expected = [
            tuple(float(v) if isinstance(v, Decimal) else v for v in row)
            for row in data
        ]
        if list(ws.iter_rows(min_row=5, values_only=True)) != expected:
            raise ValueError("Readback mismatch")
    return len(rows), len(errors)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ("requests", "transfers", "output"):
        parser.add_argument(arg)
    args = parser.parse_args()
    print("Report rows, exceptions:", build(args.requests, args.transfers, args.output))
