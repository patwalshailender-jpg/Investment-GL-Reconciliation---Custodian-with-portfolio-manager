# Investment / GL Reconciliation

A Claude plugin for month-end reconciliation of custodian or investment system holdings against the General Ledger, designed for pension fund and investment accounting teams.

## What it does

- Matches lines on security identifier (ISIN, CUSIP or SEDOL) and asset class
- Compares holding quantity and market value
- Flags breaks above a materiality threshold that you supply, plus unmatched items
- Produces an Excel working paper with summary, breaks, matched lines and sign-off fields

## Example prompt

> Reconcile the attached custodian statement to the GL extract at 31 October 2026. Base currency USD. Ask me for the materiality threshold.

## What it runs and connects to

This plugin contains a single skill (instructions only). It includes no scripts, hooks or connectors. When used, Claude may run its own code in its working environment to read your files and calculate variances.

## Data handling

The plugin itself collects, stores and sends no data. Files you share are processed within your Claude session under the terms that apply to your account.

## Disclaimer

This is a control aid. Results require preparer and reviewer sign-off and do not replace professional judgement.

## License

MIT. See LICENSE.
