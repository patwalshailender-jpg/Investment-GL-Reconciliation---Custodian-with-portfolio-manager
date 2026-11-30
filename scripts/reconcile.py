#!/usr/bin/env python3
"""Reconcile custodian / investment system holdings to the General Ledger.

Lines are matched on (security identifier, asset class). Multiple rows with the
same key (e.g. tax lots) are added together. Break / Tie status is set when the
script runs; variance figures in the workbook are live Excel formulas.
"""
import argparse
import csv
import re
import sys
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ALIASES = {
    "identifier": ["identifier", "isin", "cusip", "sedol", "security id", "security identifier"],
    "asset_class": ["asset class", "asset_class", "assetclass"],
    "quantity": ["quantity", "qty", "units", "holding", "holding quantity", "nominal"],
    "amount": ["market value", "market_value", "mv", "amount", "market value (base)", "balance"],
    "currency": ["currency", "ccy", "base currency", "base_currency"],
}
ZERO = Decimal("0")
MONEY = '#,##0.00;(#,##0.00);-'
QTY = '#,##0.####;(#,##0.####);-'
BOLD = Font(name="Arial", bold=True)
BASE = Font(name="Arial")
INPUT = Font(name="Arial", color="0000FF")
HEAD_FILL = PatternFill("solid", fgColor="D9E1F2")
RED = PatternFill("solid", bgColor="FFC7CE")
YELLOW = PatternFill("solid", fgColor="FFFF00")


class InputError(Exception):
    pass


def to_decimal(value, where):
    if isinstance(value, bool) or value is None or str(value).strip() == "":
        raise InputError(f"{where}: blank or invalid number")
    text = str(value).strip().replace(",", "")
    if re.fullmatch(r"\(.*\)", text):
        text = "-" + text[1:-1]
    try:
        number = Decimal(text)
    except InvalidOperation:
        raise InputError(f"{where}: '{value}' is not a number") from None
    if not number.is_finite():
        raise InputError(f"{where}: '{value}' is not a finite number")
    return number


def read_rows(path):
    """Return the raw table (header + rows) from a .csv or .xlsx file (first sheet)."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as handle:
            rows = list(csv.reader(handle))
    elif suffix in (".xlsx", ".xlsm"):
        book = load_workbook(path, read_only=True, data_only=True)
        rows = [list(r) for r in book.worksheets[0].iter_rows(values_only=True)]
        book.close()
    else:
        raise InputError(f"{path.name}: only .csv, .xlsx and .xlsm are supported by this script")
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    if len(rows) < 2:
        raise InputError(f"{path.name}: no data rows found")
    return rows


def map_columns(header, source):
    names = [str(h or "").strip().lower() for h in header]
    mapping = {}
    for field, options in ALIASES.items():
        found = [i for i, n in enumerate(names) if n in options]
        if len(found) > 1:
            raise InputError(f"{source}: more than one column could be '{field}'")
        if found:
            mapping[field] = found[0]
        else:
            raise InputError(f"{source}: no column found for '{field}' (accepted: {', '.join(options)})")
    return mapping


def normalise(rows, source):
    """Group rows by (identifier, asset class)."""
    cols = map_columns(rows[0], source)
    lines = {}
    for number, row in enumerate(rows[1:], start=2):
        def cell(field):
            i = cols[field]
            return row[i] if i < len(row) else None

        where = f"{source} data row {number}"
        ident = re.sub(r"\s+", "", str(cell("identifier") or "")).upper()
        asset = " ".join(str(cell("asset_class") or "").split()).title()
        ccy = str(cell("currency") or "").strip().upper()
        if not ident or not asset or not ccy:
            raise InputError(f"{where}: identifier, asset class and currency are all required")
        qty = to_decimal(cell("quantity"), where + " quantity")
        amount = to_decimal(cell("amount"), where + " amount")
        line = lines.setdefault((ident, asset), {"qty": ZERO, "amount": ZERO, "ccy": ccy, "rows": 0})
        if line["ccy"] != ccy:
            raise InputError(f"{where}: {ident} appears in two currencies on the same side")
        line["qty"] += qty.quantize(Decimal("0.000001"))
        line["amount"] += amount.quantize(Decimal("0.0001"))
        line["rows"] += 1
    return lines


def amount_limit(gl_amount, abs_threshold, pct_threshold):
    """Lower of the absolute and percentage limits; percentage ignored if GL is zero."""
    limits = [abs_threshold]
    if pct_threshold is not None and gl_amount != 0:
        limits.append(abs(gl_amount) * pct_threshold / 100)
    return min(limits)


def reconcile(custodian, ledger, abs_threshold, pct_threshold=None, qty_tolerance=ZERO):
    results = []
    for key in sorted(set(custodian) | set(ledger)):
        c, g = custodian.get(key), ledger.get(key)
        reasons = []
        if g is None:
            reasons.append("Unmatched-Custodian")
        elif c is None:
            reasons.append("Unmatched-GL")
        else:
            if abs(c["qty"] - g["qty"]) > qty_tolerance:
                reasons.append("Quantity Break")
            if c["ccy"] != g["ccy"]:
                reasons.append("Currency Mismatch")
            elif abs(c["amount"] - g["amount"]) > amount_limit(g["amount"], abs_threshold, pct_threshold):
                reasons.append("Amount Break")
        notes = []
        for label, side in (("Custodian", c), ("GL", g)):
            if side and side["rows"] > 1:
                notes.append(f"{label}: {side['rows']} rows aggregated")
        results.append({"key": key, "cust": c, "gl": g, "reasons": reasons, "note": "; ".join(notes)})
    return results


def safe_write(sheet, row, col, value, number_format=None, font=BASE):
    """Write a value; text from source files is never treated as a formula."""
    if isinstance(value, Decimal):
        value = float(value)
    cell = sheet.cell(row=row, column=col, value=value)
    if isinstance(value, str):
        cell.data_type = "s"
    cell.font = font
    if number_format:
        cell.number_format = number_format
    return cell


def header_row(sheet, headers, widths):
    for col, (text, width) in enumerate(zip(headers, widths), start=1):
        cell = safe_write(sheet, 1, col, text, font=BOLD)
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        sheet.column_dimensions[get_column_letter(col)].width = width
    sheet.freeze_panes = "A2"


def detail_sheet(sheet, items):
    headers = ["Identifier", "Asset Class", "Cust Ccy", "GL Ccy", "Custodian Qty", "GL Qty",
               "Qty Variance", "Custodian MV", "GL MV", "Amount Variance", "% Variance",
               "Break Type", "System Note", "Comment / Resolution", "Abs Variance"]
    header_row(sheet, headers, [18, 16, 9, 9, 15, 15, 13, 17, 17, 17, 11, 34, 30, 36, 17])
    for r, item in enumerate(items, start=2):
        c, g = item["cust"] or {}, item["gl"] or {}
        values = [item["key"][0], item["key"][1], c.get("ccy"), g.get("ccy")]
        for col, value in enumerate(values, start=1):
            safe_write(sheet, r, col, value)
        safe_write(sheet, r, 5, c.get("qty"), QTY, INPUT)
        safe_write(sheet, r, 6, g.get("qty"), QTY, INPUT)
        safe_write(sheet, r, 8, c.get("amount"), MONEY, INPUT)
        safe_write(sheet, r, 9, g.get("amount"), MONEY, INPUT)
        mismatch = "Currency Mismatch" in item["reasons"]
        formulas = {7: (f"=E{r}-F{r}", QTY)}
        if not mismatch:
            formulas[10] = (f"=H{r}-I{r}", MONEY)
            formulas[11] = (f'=IF(N(I{r})=0,"n/a",J{r}/ABS(I{r}))', "0.00%;(0.00%);-")
        for col, (formula, fmt) in formulas.items():
            cell = sheet.cell(row=r, column=col, value=formula)
            cell.font, cell.number_format = BASE, fmt
        safe_write(sheet, r, 12, "; ".join(item["reasons"]) or "Tie")
        safe_write(sheet, r, 13, item["note"])
        sheet.cell(row=r, column=14).fill = YELLOW
        absolute = sheet.cell(row=r, column=15, value=0 if mismatch else f"=ABS(N(H{r})-N(I{r}))")
        absolute.font, absolute.number_format = BASE, MONEY
    sheet.auto_filter.ref = f"A1:O{max(len(items) + 1, 1)}"


def build_workbook(results, raw_cust, raw_gl, meta):
    book = Workbook()
    summary = book.active
    summary.title = "Summary"
    breaks = [x for x in results if x["reasons"]]
    ties = [x for x in results if not x["reasons"]]
    breaks.sort(key=lambda x: abs((x["cust"] or {}).get("amount", ZERO) - (x["gl"] or {}).get("amount", ZERO)),
                reverse=True)
    breaks_sheet = book.create_sheet("Breaks")
    detail_sheet(breaks_sheet, breaks)
    detail_sheet(book.create_sheet("Matched (Tied)"), ties)
    if breaks:
        breaks_sheet.conditional_formatting.add(
            f"L2:L{len(breaks) + 1}", FormulaRule(formula=['$L2<>""'], fill=RED))
    for title, rows in (("Raw Custodian", raw_cust), ("Raw GL", raw_gl)):
        sheet = book.create_sheet(title)
        header_row(sheet, [str(h or "") for h in rows[0]], [20] * len(rows[0]))
        for r, row in enumerate(rows[1:], start=2):
            for col, value in enumerate(row, start=1):
                safe_write(sheet, r, col, value)

    header_row(summary, ["Item", "Value"], [60, 28])
    b, t = "Breaks", "'Matched (Tied)'"

    def both(template):
        return "=" + template.format(s=b) + "+" + template.format(s=t)

    amount_col = {
        "Custodian": get_column_letter(map_columns(raw_cust[0], "Custodian")["amount"] + 1),
        "GL": get_column_letter(map_columns(raw_gl[0], "GL")["amount"] + 1),
    }
    rows = [
        ("Reporting date", meta["as_of"], None),
        ("Custodian source rows", len(raw_cust) - 1, "0"),
        ("GL source rows", len(raw_gl) - 1, "0"),
        ("Custodian security lines", both("COUNT({s}!E:E)"), "0"),
        ("GL security lines", both("COUNT({s}!F:F)"), "0"),
        ("Lines matched on both sides", 
         f'=COUNTIFS({b}!C:C,"?*",{b}!D:D,"?*")-1+COUNTIFS({t}!C:C,"?*",{t}!D:D,"?*")-1', "0"),
        ("Lines tied", f"=COUNTA({t}!A:A)-1", "0"),
        ("Lines with breaks", f"=COUNTA({b}!A:A)-1", "0"),
        ("Currency mismatches (excluded from variance)", f'=COUNTIF({b}!L:L,"*Currency Mismatch*")', "0"),
        ("Custodian total MV (as reported, mixed ccy if any)", both("SUM({s}!H:H)"), MONEY),
        ("GL total MV (as reported, mixed ccy if any)", both("SUM({s}!I:I)"), MONEY),
        ("Net difference (Custodian - GL)", "=B11-B12", MONEY),
        ("Total absolute variance on breaks", f"=SUM({b}!O:O)", MONEY),
        ("Materiality threshold - amount", meta["abs"], MONEY),
        ("Materiality threshold - percent of GL (lower limit applies)",
         "Not applied" if meta["pct"] is None else float(meta["pct"]) / 100, "0.00%"),
        ("Quantity tolerance (units)", meta["qty_tol"], QTY),
        ("Base currency", meta["ccy"], None),
        ("Check: custodian total agrees to raw data",
         f"=IF(ABS(B11-SUM('Raw Custodian'!{amount_col['Custodian']}:{amount_col['Custodian']}))<0.005,\"OK\",\"CHECK\")", None),
        ("Check: GL total agrees to raw data",
         f"=IF(ABS(B12-SUM('Raw GL'!{amount_col['GL']}:{amount_col['GL']}))<0.005,\"OK\",\"CHECK\")", None),
        ("Prepared by / date", None, None),
        ("Reviewed by / date", None, None),
        ("Approved by / date", None, None),
    ]
    for r, (label, value, fmt) in enumerate(rows, start=2):
        safe_write(summary, r, 1, label)
        if isinstance(value, str) and value.startswith("="):
            cell = summary.cell(row=r, column=2, value=value)
            cell.font = BASE
            if fmt:
                cell.number_format = fmt
        else:
            safe_write(summary, r, 2, value, fmt, INPUT)
        if label.endswith("/ date"):
            summary.cell(row=r, column=2).fill = YELLOW
    safe_write(summary, len(rows) + 3, 1,
               "Yellow cells are for the reviewer. Break / Tie status is fixed at run time: "
               "re-run the script after changing source data or thresholds.")
    for sheet in book.worksheets:
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
    return book


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--custodian", required=True)
    parser.add_argument("--gl", required=True)
    parser.add_argument("--threshold-amount", required=True, help="in base currency; no default")
    parser.add_argument("--threshold-pct", help="percent of GL amount, e.g. 0.5")
    parser.add_argument("--base-currency", required=True)
    parser.add_argument("--qty-tolerance", default="0")
    parser.add_argument("--as-of", required=True, help="reporting date, YYYY-MM-DD")
    parser.add_argument("--output", required=True)
    args = parser.parse_args(argv)
    try:
        date.fromisoformat(args.as_of)
        if not re.fullmatch(r"[A-Za-z]{3}", args.base_currency):
            raise InputError("--base-currency must be a three-letter code")
        abs_t = to_decimal(args.threshold_amount, "--threshold-amount")
        pct_t = None if args.threshold_pct is None else to_decimal(args.threshold_pct, "--threshold-pct")
        tol = to_decimal(args.qty_tolerance, "--qty-tolerance")
        if abs_t < 0 or tol < 0 or (pct_t is not None and pct_t < 0):
            raise InputError("thresholds and tolerance cannot be negative")
        raw_c, raw_g = read_rows(args.custodian), read_rows(args.gl)
        cust, ledger = normalise(raw_c, "Custodian"), normalise(raw_g, "GL")
        raw_c = numeric_raw(raw_c, "Custodian")
        raw_g = numeric_raw(raw_g, "GL")
    except (InputError, OSError, ValueError) as error:
        sys.exit(f"Input error: {error}")
    results = reconcile(cust, ledger, abs_t, pct_t, tol)
    base = args.base_currency.upper()
    other = sorted({x["ccy"] for x in list(cust.values()) + list(ledger.values())} - {base})
    if other:
        print(f"WARNING: non-base currencies present ({', '.join(other)}). Totals and thresholds "
              f"assume {base}; convert or review these lines separately.")
    if not set(cust) & set(ledger):
        print("WARNING: no lines matched. Check identifier types (a cross-reference table may be needed).")
    meta = {"abs": abs_t, "pct": pct_t, "qty_tol": tol, "ccy": base, "as_of": args.as_of}
    Path(args.output).parent.mkdir(parents=True, exist_ok=True)
    build_workbook(results, raw_c, raw_g, meta).save(args.output)
    count = sum(1 for x in results if x["reasons"])
    print(f"Lines: {len(results)} | Breaks: {count} | Tied: {len(results) - count} | Saved: {args.output}")
    return results


def numeric_raw(rows, source):
    """Keep raw tables as received, but store quantity and amount as numbers."""
    cols = map_columns(rows[0], source)
    out = [list(rows[0])]
    for row in rows[1:]:
        row = list(row)
        for field in ("quantity", "amount"):
            row[cols[field]] = to_decimal(row[cols[field]], f"{source} {field}")
        out.append(row)
    return out


if __name__ == "__main__":
    main()
