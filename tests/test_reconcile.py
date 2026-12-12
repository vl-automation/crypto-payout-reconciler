from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from reconcile import build, read, reconcile

S = Path(__file__).resolve().parents[1] / "samples"
A = S / "payout_requests.csv"
B = S / "onchain_transfers.csv"
R = read(A)[0]


def test_sample(tmp_path):
    path = tmp_path / "out.xlsx"
    assert build(A, B, path) == (12, 10)
    wb = load_workbook(path)
    assert wb.sheetnames == ["Summary", "Reconciliation", "Exceptions"]
    rows = list(wb["Reconciliation"].iter_rows(min_row=5, values_only=True))
    assert [r[3] for r in rows] == [
        "MATCHED",
        "MATCHED",
        "AMOUNT_MISMATCH",
        "FEE_MISMATCH",
        "NETWORK_MISMATCH",
        *["DUPLICATE_TX"] * 3,
        "MISSING_ONCHAIN",
        "TOKEN_MISMATCH",
        "RECIPIENT_MISMATCH",
        "UNEXPECTED_TX",
    ]
    assert rows[2][6] == -0.05 and rows[3][9] == 0.05
    assert rows[8][5] is None and rows[9][6] is None
    assert list(wb["Exceptions"].iter_rows(min_row=5, values_only=True)) == rows[2:]
    assert sorted(r[16] for r in rows if r[16]) == list(range(2, 11))
    assert sorted(r[17] for r in rows if r[17]) == list(range(2, 12))
    assert wb["Summary"]["B9"].value == 3
    assert wb["Summary"]["D8"].value == 10


def test_five_without_index(tmp_path):
    lines = A.read_text().splitlines()[:6]
    p = tmp_path / "wallet_export.csv"
    p.write_text(
        "\n".join(
            line.replace("," + line.split(",")[1] + ",", ",", 1) for line in lines
        )
    )
    rows = read(p)
    assert [r[3] for r in reconcile(rows, rows[::-1])] == ["MATCHED"] * 5
    assert {r[3] for r in reconcile(rows, rows + [rows[0]])} == {
        "MATCHED",
        "DUPLICATE_TX",
    }


def test_index():
    assert [r[3] for r in reconcile([R], [{**R, "event_index": "1"}])] == [
        "MISSING_ONCHAIN",
        "UNEXPECTED_TX",
    ]
    assert all(
        r[3] == "DUPLICATE_TX" for r in reconcile([R, R], [{**R, "event_index": ""}])
    )


@pytest.mark.parametrize(
    "key,value,flag",
    [
        ("amount", Decimal("120.000001"), "AMOUNT_MISMATCH"),
        ("fee", Decimal("0.99"), "FEE_MISMATCH"),
        ("network", "Base", "NETWORK_MISMATCH"),
        ("token", "USDC", "TOKEN_MISMATCH"),
        ("recipient", "recipient-a", "RECIPIENT_MISMATCH"),
    ],
)
def test_field(key, value, flag):
    assert next(iter(reconcile([R], [{**R, key: value}])))[3] == flag


def test_hash_and_multiple():
    assert [r[3] for r in reconcile([R], [{**R, "tx_hash": "DEMO-01"}])] == [
        "MISSING_ONCHAIN",
        "UNEXPECTED_TX",
    ]
    assert (
        next(iter(reconcile([R], [{**R, "fee": Decimal(0), "amount": Decimal(121)}])))[
            3
        ]
        == "AMOUNT_MISMATCH, FEE_MISMATCH"
    )


@pytest.mark.parametrize("amount", ["NaN", "-1", "0", "1e3", "1.0000001", ""])
def test_invalid(tmp_path, amount):
    p = tmp_path / "bad.csv"
    p.write_text(A.read_text().replace("120.00", amount))
    with pytest.raises(ValueError):
        read(p)
