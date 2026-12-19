# Binance Spot USDT Symbol Validator

A read-only full-market inventory of Binance USDT-quoted pairs, generated directly from Binance public exchange metadata.

## Data source and selection

The workflow requests `GET /api/v3/exchangeInfo` from Binance's public market-data endpoint. It enumerates **every returned symbol whose `quoteAsset` is `USDT`**. It does not depend on `data/symbols.txt`.

A pair is classified as `active_spot_usdt` when all of the following are true:

- `quoteAsset == "USDT"`
- `status == "TRADING"`
- `isSpotTradingAllowed == true`

The Excel workbook also retains every USDT-quoted pair, including pairs that are not currently active for Spot, together with their reported status and Spot permission.

## Run

GitHub Actions → **Validate Binance Spot USDT Symbols** → **Run workflow**.

The workflow is manual-only (`workflow_dispatch`). It downloads public exchange metadata and creates Excel, CSV, and JSON reports as a downloadable artifact.

## Outputs

- `output/binance_spot_usdt_validation.xlsx`
  - `All_USDT_Pairs`: every USDT-quoted symbol returned by Binance
  - `Active_Spot_USDT`: only pairs meeting all three active Spot conditions
  - `Summary`: timestamp, source, counts, and safety metadata
- `output/binance_all_usdt_pairs.csv`: all USDT-quoted pairs
- `output/binance_active_spot_usdt_symbols.csv`: active Spot/USDT pairs
- `output/validation_summary.json`: machine-readable run summary

## Safety

This project reads public exchange metadata only. It does not request prices or candles, use account credentials, call private account endpoints, or place orders. The existing `data/symbols.txt` file is retained for reference but is not used by this full-market inventory. The workflow remains manual-only and does not modify the separate trading scanner.
