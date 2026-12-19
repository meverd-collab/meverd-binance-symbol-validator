# Binance Spot USDT Symbol Validator

A read-only validator for base-asset tickers against Binance Spot USDT market metadata.

## Input

Put one base ticker per line in `data/symbols.txt`. Keep duplicate lines: they are counted in the Duplicates sheet. The validator also accepts an optional `USDT` suffix and strips it before checking.

## Validation rules

A pair is `ACTIVE_SPOT_USDT` only when the exact `BASEUSDT` market exists, `quoteAsset` is `USDT`, `status` is `TRADING`, and `isSpotTradingAllowed` is true. Existing but unavailable markets are `INACTIVE_OR_NOT_SPOT`; absent pairs are `PAIR_NOT_FOUND`.

## Run

GitHub Actions → **Validate Binance Spot USDT Symbols** → **Run workflow**. The workflow is manual-only (`workflow_dispatch`). It downloads public exchange metadata and creates an Excel workbook, CSV, and JSON summary as a downloadable artifact.

## Safety

This project reads public market metadata only. It does not request candles, use account credentials, call trading endpoints, or place orders. It does not modify the separate trading scanner.

## Outputs

- `output/binance_spot_usdt_validation.xlsx` (Validation, Duplicates, Summary sheets)
- `output/binance_spot_usdt_validation.csv`
- `output/validation_summary.json`
