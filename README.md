# AP three-way match validator

[Explore the interactive example](https://vl-automation.github.io/ap-3way-match-validator/) · [Download the Excel report](docs/three_way_match.xlsx)

Compare three read-only CSV files locally. The synthetic batch has 10 invoice lines. Three match and seven need review. The last line exceeds both price and quantity limits, so the Exceptions sheet has eight findings.

## Run with Python 3.13+ and uv

```sh
uv sync --locked
uv run match_ap.py
uv run pytest -q
uv run ruff check .
uv run ruff format --check .
```

The script reads `samples/` and writes `out/three_way_match.xlsx`. Summary counts invoice lines separately from findings. Exceptions lists one finding per row with source records, GRN IDs, units and prices. CSV headers count as record 1.

## Matching rules

- Use a complete snapshot in one currency (USD), one unit per SKU, positive integer quantities and nonnegative prices with up to two decimals. Use the exact sample headers and case-sensitive identifiers.
- Each supplier, PO and SKU identifies one order line. Aggregate distinct goods receipts for that line. Reject duplicate PO lines, duplicate receipt IDs on a line, orphan receipts and malformed fields.
- Process invoices in file order. A repeated supplier, invoice and line ID is a duplicate even if values change. Only the first occurrence counts. Distinct lines of one invoice are valid.
- Flag missing PO or SKU. For known lines, check unit price against the PO and cumulative billed quantity against the lower of ordered and received units. Missing receipts get their own finding. Earlier nonduplicate lines count even when flagged for review.
- Zero tolerance for overcharges. No date cutoffs, currency conversion, tax, returns, fuzzy matching, database access or payment actions. The review queue requires human judgment.

The browser demo runs locally in JavaScript and supports custom CSV files, column mapping and configurable price tolerances. The Python reference implementation uses a stricter input schema and checks for overcharges. Both reproduce the published ten-line example. Their behavior differs for some custom inputs.

## Licensing

This repository is publicly available for inspection. No open-source license has been granted. Commercial reuse requires separate permission.
