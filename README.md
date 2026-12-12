# Payout reconciliation

Compare two normalized CSV exports locally. All examples use fictional identifiers.
No wallet access, blockchain queries, cloud services or keys are required.

![Sample reconciliation](docs/preview.png)

## Windows quick start

Install Python 3.13 and uv. The first sync needs cached packages or network access.
From this directory run

```powershell
uv sync --locked --python 3.13
uv run --offline --locked python reconcile.py samples/payout_requests.csv samples/onchain_transfers.csv out/reconciliation.xlsx
uv run --offline --locked python preview.py
uv run --offline --locked pytest -q
uv run --offline --locked ruff check .
uv run --offline --locked ruff format --check .
```

The last argument to reconcile.py is the output path. Existing output is replaced.
The preview is designed for this sample and uses Windows Segoe UI fonts.

## Input contract

Both UTF-8 exports use the same ordered fields
`tx_hash,event_index,network,token,recipient,amount,fee`.
The event_index column may be omitted. Use the same event numbering convention on both sides.
The input paths can also point to invoices.csv and wallet_export.csv in this format.

- Treat hashes and recipients as exact case-sensitive strings. This checks consistency between exports, not address validity or settlement.
- Networks are TRC-20, Base, Arbitrum and Solana. Tokens are USDT and USDC.
- Amount is the positive payment to the recipient. Fee is a separate nonnegative amount in the same token. Normalize native gas fees before import. Both support eight integer and six fractional digits.
- Compare amounts and fees separately with Decimal. A fee never excuses a short payment. Deltas are actual minus expected. No delta is computed across different tokens or unpaired rows.
- Group by hash, then by event index if every row in that group has one. Different indices represent separate transfers. Without complete indices, only unique one-to-one hashes can match. Rows with a repeated key on either side stay unpaired and are flagged individually.
- Summary counts each applicable flag. Reconciliation includes source line numbers. Exceptions excludes matched pairs. A single paired row can carry multiple discrepancies.

## Review fixture

Nine requests and ten transfers produce twelve report rows. The two events under demo-01 match even in reverse order. The next three hashes test an amount shortfall of 0.05, an extra fee of 0.05 and a network difference. For demo-05 one request and two transfers generate three duplicate rows. The remaining cases cover missing transfer, wrong token, wrong recipient and unexpected transfer. Expect ten exception rows in total.
