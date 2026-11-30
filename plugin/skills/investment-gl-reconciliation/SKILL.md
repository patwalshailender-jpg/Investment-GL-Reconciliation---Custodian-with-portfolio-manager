---
name: investment-gl-reconciliation
description: Reconciles investment/custodian holdings vs General Ledger (GL) at month-end for a pension fund investment unit — matching on security identifier (ISIN/CUSIP/SEDOL) and asset class, comparing market value and holding quantity, flagging breaks above a materiality threshold plus unmatched items. Accepts source data in ANY format — Excel/CSV, Word, PowerPoint, PDF (digital or scanned), images, ZIP archives, or data pasted in chat. Produces an Excel reconciliation workbook with a breaks tab ready for board/audit committee review. Use whenever the user asks to reconcile custodian vs GL data, investment positions vs accounting records, month-end investment reconciliation, or position break analysis — even for casual phrasing like "reconcile these two files," or when statements are uploaded in any file type. Trigger proactively whenever two investment/accounting data sources are provided together, in any format, with a request to compare, match, or tie out balances.
---

# Investment / GL Reconciliation (Month-End)

Reconciles custodian/investment management system data against the General Ledger for a
pension fund investment unit, at the security level, for month-end close.

## When to use this

- User provides two files (custodian/IMS export and GL extract) and asks to reconcile,
  compare, tie out, or match them.
- User asks for a "month-end investment reconciliation," "position break report,"
  "custodian vs GL recon," or similar.
- User pastes data for both sides directly in chat and asks for a comparison.

## Inputs expected

Two data sources, each containing at minimum, per security line:
- Security identifier (ISIN, CUSIP, or SEDOL — accept whichever is present)
- Asset class (e.g. Equity, Fixed Income, Cash, Alternatives, Derivatives)
- Holding quantity / units
- Market value / amount (in base currency; note if multi-currency — see Edge Cases)

### Accepted file formats

The custodian/IMS side and the GL side can each arrive in **any** of the following —
they don't need to match each other's format:

- **Excel**: `.xlsx`, `.xlsm`, `.xls`, `.ods`, `.csv`, `.tsv`
- **Word**: `.docx`, `.doc` (e.g. a GL extract or custodian statement pasted into a memo,
  or a table embedded in a Word doc)
- **PowerPoint**: `.pptx`, `.ppt` (e.g. position data on a board-pack slide)
- **PDF**: both digitally-authored (text layer) and scanned/image-only
- **Images**: `.jpg`, `.png`, `.gif`, `.webp` (e.g. a photographed or screenshotted
  statement)
- **Data pasted directly in chat**
- **ZIP archives** containing any of the above (e.g. a custodian data pack with several
  statement files, or a month-end folder zipped for transfer)

### How to read each format

Before extracting anything, consult `/mnt/skills/public/file-reading/SKILL.md` — it is
the router for exactly this situation and names the right tool per extension. Do not
`cat` a binary file or guess at a parser.

- **xlsx/xlsm/xls/ods, docx/doc, pptx/ppt** → use `extract-text` first per the file-reading
  skill's dispatch table; fall back to the dedicated `xlsx`, `docx`, or `pptx` skill's
  Python approach (`openpyxl`/`pandas`, `python-docx`, `python-pptx`) if `extract-text`
  doesn't cleanly yield tabular data. Legacy `.doc`/`.ppt`/`.xls` need the conversion or
  engine steps documented there.
- **PDF** → run `pdfinfo` and `pdffonts` first to check for a text layer, per the
  file-reading skill's PDF section. If fonts are listed, extract text with `pdftotext` and
  parse the table structure. If no fonts are listed (scanned/raster), go to the
  `pdf-reading` skill for page rasterization and OCR — do not assume a scan has no
  extractable data without trying OCR first.
- **Images** → already visible as vision input; read the position table directly from the
  image. If precise figures are unclear at the displayed resolution, note that OCR
  (`pytesseract`) is available as a fallback per the file-reading skill, and flag any digit
  that remains ambiguous rather than guessing a number.
- **Data pasted in chat** → parse directly from the message text.
- **ZIP archives** → per the file-reading skill's archive guidance: **list contents first,
  never auto-extract**. Use `unzip -l archive.zip` to see what's inside. Identify which
  file(s) hold custodian data and which hold GL data (by name or by extracting just that
  one file with `unzip -p archive.zip path/inside/file.xlsx`), then read each with the
  method above for its actual format. If the archive contains many files and it's unclear
  which are relevant, list the contents to the user and ask rather than extracting
  everything blindly. Never extract an archive's full contents to disk without checking the
  listing first — archives can be large or contain unexpected structures.

### After extraction

Regardless of source format, the goal is always the same: end up with two tabular
DataFrames (or equivalent structures) carrying identifier, asset class, quantity, and
amount per line, before matching begins.

If column names differ from the expected fields (e.g. "Qty" vs "Quantity", "MV" vs
"Market Value"), infer the mapping and confirm with the user before proceeding if there's
genuine ambiguity — otherwise proceed with the sensible mapping and state the assumption.

If extraction from a scanned PDF, image, or converted legacy document produces figures
that look unreliable (misread digits, merged columns, OCR artifacts), say so explicitly
and show the user the raw extracted values for spot-checking before running the
reconciliation — do not silently reconcile against low-confidence data.

If a matching identifier field is missing or inconsistent between the two files (e.g. one
side uses ISIN, other uses internal security code with no mapping), flag this to the user
immediately rather than guessing at a match.

## Workflow

1. **Identify each file's format and extract into a DataFrame.** Follow the "How to read
   each format" section above — route through `/mnt/skills/public/file-reading/SKILL.md`
   for dispatch, and the dedicated `xlsx`, `docx`, `pptx`, or `pdf-reading` skill as needed.
   Use `/mnt/skills/public/xlsx/SKILL.md` guidance for the final Excel output regardless of
   what format the inputs were.
2. **Normalize.** Standardize column names, identifier formatting (strip whitespace, upper
   case ISIN/CUSIP/SEDOL), and asset class labels across both sides.
3. **Match.** Join on (security identifier + asset class). Three resulting buckets:
   - **Matched** — present in both, key fields to compare
   - **Custodian-only** — in custodian/IMS file, missing from GL
   - **GL-only** — in GL file, missing from custodian/IMS
4. **Compare matched lines.** For each matched line, calculate:
   - Quantity variance = Custodian Qty − GL Qty
   - Amount variance = Custodian MV − GL MV
   - % variance where the GL base is non-zero
5. **Apply materiality threshold.** Always ask the user for the threshold if not already
   given — do not default to any specific currency or amount. A reasonable structure to
   propose (letting the user fill in the number and currency) is "flag variances over
   [amount in base currency] or [X]%, whichever is lower," but the actual figure and
   currency must come from the user or from the fund's stated base currency in the source
   data. Mark each matched line as **Break** or **Tie** accordingly. All custodian-only and
   GL-only lines are automatically breaks (unmatched items).
6. **Always use Python for the arithmetic** — do not eyeball or hand-calculate variances.
   Verify totals (sum of custodian amounts, sum of GL amounts, sum of variances) reconcile
   arithmetically before presenting results.
7. **Build the Excel output** (see Output Format below).
8. **Summarize in chat**: total number of lines reconciled, number of breaks, total
   variance amount, and the largest 3–5 breaks by absolute value — in a concise table, not
   prose paragraphs.

## Output Format

Build an Excel workbook (use the `xlsx` skill for formatting conventions) with these tabs:

1. **Summary** — total lines each side, matched count, breaks count, total absolute
   variance, materiality threshold applied, prepared-by/date placeholder fields for sign-off.
2. **Breaks** — every unmatched or over-threshold line: identifier, asset class, custodian
   qty/amount, GL qty/amount, variance (qty & amount), % variance, break type
   (Unmatched-Custodian / Unmatched-GL / Quantity Break / Amount Break), and a blank
   "Comment/Resolution" column for the reviewer to fill in.
3. **Matched (Tied)** — full detail of lines within threshold, for audit trail completeness.
4. **Raw Data** (optional, if source files were small enough) — both original datasets as
   received, unmodified, for traceability.

Formatting: bold headers, freeze top row, currency formatting on amount columns, conditional
formatting (red fill) on the Break Type column in the Breaks tab. Keep it audit-committee
ready — this may go straight into board/audit pack working papers per the user's KPIs.

## Edge Cases

- **Multi-currency positions**: if base currencies differ between custodian and GL, flag
  this explicitly rather than netting FX silently — FX differences should appear as their
  own variance driver, not be absorbed into the amount variance without comment.
- **Corporate actions / trade date vs settlement date timing differences**: if a break looks
  like it could be a timing difference (e.g. a trade near month-end), note this as a
  possible explanation in the Comment column rather than asserting it as fact.
- **Partial identifier overlap** (e.g. ISIN present on one side, only CUSIP on the other):
  ask the user if a cross-reference/mapping table is available before treating lines as
  unmatched.
- **Large file sizes**: if files are large, do the matching/variance calc in Python and only
  surface the Breaks + Summary tabs in detail in chat, referring to the full workbook for
  the Matched/Raw tabs.
- **Non-tabular or low-confidence sources** (scanned PDFs, photos, legacy formats requiring
  conversion): always show the user the extracted table before reconciling, so they can
  catch OCR/extraction errors before those errors flow into break figures. Never present a
  break as real if it may just be a misread digit.
- **Mixed source formats**: the two sides don't need to match format (e.g. custodian data
  from a PDF statement vs GL data from an Excel export is fine) — normalize both into the
  same tabular structure before matching, regardless of origin.

## Tone and citations

Per the user's standing preferences: keep chat summaries concise, structured, and
professional. Do not cite IFRS/regulatory sources for this task unless the user specifically
asks about the accounting treatment of a break (e.g. classification questions) — reconciliation
itself is a mechanical/control exercise, not a technical accounting position.
