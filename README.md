# Investment / GL Reconciliation

Month-end reconciliation of custodian or investment management system (IMS) holdings against the General Ledger, at security level, for a pension fund investment unit.

## Contents

| Path | Purpose |
|---|---|
| `skills/investment-gl-reconciliation/SKILL.md` | Claude skill describing the full workflow |
| `.claude-plugin/plugin.json` | Claude plugin manifest |
| `scripts/reconcile.py` | Stand-alone Python reconciliation script |
| `sample_data/` | Dummy custodian and GL files (fictitious figures) |
| `examples/sample_reconciliation.xlsx` | Output produced from the dummy files |
| `tests/` | Automated tests of the break logic |

## Quick start

Requires Python 3.9 or later.

```bash
pip install -r requirements.txt
python scripts/reconcile.py \
  --custodian sample_data/custodian_sample.csv \
  --gl sample_data/gl_sample.csv \
  --threshold-amount 1000 --threshold-pct 0.5 \
  --base-currency USD --as-of 2026-10-31 \
  --output output/reconciliation.xlsx
```

The threshold values above are illustrative only. Use your approved materiality threshold.

## Input format

CSV or Excel (first sheet, header in the first non-blank row), one file per side.

| Field | Accepted column names |
|---|---|
| Identifier | ISIN, CUSIP, SEDOL, Identifier, Security ID, Security Identifier |
| Asset class | Asset Class, Asset_Class, AssetClass |
| Quantity | Quantity, Qty, Units, Holding, Holding Quantity, Nominal |
| Market value | Market Value, Market_Value, MV, Amount, Market Value (Base), Balance |
| Currency | Currency, CCY, Base Currency, Base_Currency |

Each file needs exactly one column per field. Both sides must use the same identifier type.
Remove report footers and total rows before running.

The script reads CSV, XLSX and XLSM only. PDF, Word, PowerPoint, image and ZIP sources are handled by the Claude skill, which extracts them first.

## Break logic

| Result | Rule |
|---|---|
| Unmatched-Custodian | In custodian file, not in GL |
| Unmatched-GL | In GL, not in custodian file |
| Quantity Break | Absolute quantity difference exceeds `--qty-tolerance` (default 0) |
| Amount Break | Absolute value difference exceeds the lower of the amount limit and the percentage of GL value (amount limit only if GL is zero or no percentage is given) |
| Currency Mismatch | Currencies differ; values are not compared or netted |
| Tie | None of the above |

Lines are matched on identifier plus asset class. Several rows with the same key are added together and noted.
A security classified differently on each side therefore appears as two unmatched lines.

## Output

Excel workbook with `Summary`, `Breaks`, `Matched (Tied)`, `Raw Custodian` and `Raw GL` tabs, control checks, and sign-off fields.
Variances and totals are Excel formulas. Break / Tie status is fixed at run time, so re-run after changing data or thresholds.
Totals do not convert foreign currency.

## Data protection

Do not commit real holdings, ledger extracts, statements or reconciliation outputs, particularly to a public repository.
`.gitignore` blocks common data file types, but it does not protect files uploaded through the GitHub website or force-added.

## Tests

```bash
pip install pytest
python -m pytest -q
```

## Disclaimer

This is a control aid. Results require preparer and reviewer sign-off.

## License

MIT. See `LICENSE`.
