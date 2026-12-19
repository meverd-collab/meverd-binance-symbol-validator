#!/usr/bin/env python3
import csv
import json
import os
import sys
import urllib.request
from collections import Counter
from datetime import datetime, timezone

OUT = "output"
ENDPOINTS = [
    "https://data-api.binance.vision/api/v3/exchangeInfo",
    "https://api.binance.com/api/v3/exchangeInfo",
    "https://api1.binance.com/api/v3/exchangeInfo",
    "https://api2.binance.com/api/v3/exchangeInfo",
]

def fetch_exchange_info():
    errors = []
    for endpoint in ENDPOINTS:
        try:
            req = urllib.request.Request(
                endpoint,
                headers={"User-Agent": "MEVERD-Binance-Symbol-Validator/2.0"},
            )
            with urllib.request.urlopen(req, timeout=30) as response:
                payload = json.loads(response.read().decode("utf-8"))
            if not isinstance(payload.get("symbols"), list):
                raise ValueError("Unexpected exchangeInfo response: symbols is not a list")
            return endpoint, payload["symbols"]
        except Exception as exc:
            errors.append(f"{endpoint}: {exc}")
    raise RuntimeError("All Binance metadata endpoints failed: " + " | ".join(errors))

def market_row(market):
    status = market.get("status", "")
    spot_allowed = market.get("isSpotTradingAllowed", False)
    active = status == "TRADING" and spot_allowed is True
    permissions = market.get("permissions") or []
    permission_sets = market.get("permissionSets") or []
    return {
        "symbol": market.get("symbol", ""),
        "base_asset": market.get("baseAsset", ""),
        "quote_asset": market.get("quoteAsset", ""),
        "market_status": status,
        "spot_trading_allowed": spot_allowed,
        "active_spot_usdt": active,
        "permissions": ", ".join(str(x) for x in permissions),
        "permission_sets": json.dumps(permission_sets, ensure_ascii=False),
    }

def write_csv(path, rows, fields):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)

def main():
    endpoint, markets = fetch_exchange_info()

    # Enumerate directly from Binance; the local symbols.txt is not an input.
    usdt_markets = [m for m in markets if m.get("quoteAsset") == "USDT"]
    all_rows = sorted((market_row(m) for m in usdt_markets), key=lambda r: r["symbol"])
    active_rows = [r for r in all_rows if r["active_spot_usdt"]]

    os.makedirs(OUT, exist_ok=True)
    fields = [
        "symbol", "base_asset", "quote_asset", "market_status",
        "spot_trading_allowed", "active_spot_usdt", "permissions", "permission_sets",
    ]
    write_csv(os.path.join(OUT, "binance_all_usdt_pairs.csv"), all_rows, fields)
    write_csv(os.path.join(OUT, "binance_active_spot_usdt_symbols.csv"), active_rows, fields)

    status_counts = Counter(r["market_status"] or "UNKNOWN" for r in all_rows)
    summary = {
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "metadata_endpoint": endpoint,
        "exchange_symbol_count": len(markets),
        "all_usdt_pair_count": len(all_rows),
        "active_spot_usdt_pair_count": len(active_rows),
        "inactive_or_spot_not_allowed_count": len(all_rows) - len(active_rows),
        "market_status_counts": dict(sorted(status_counts.items())),
        "source": "Binance public exchangeInfo metadata",
        "input_file_used": False,
        "market_data_only": True,
        "candles_requested": False,
        "account_credentials_used": False,
        "orders_placed": False,
    }
    with open(os.path.join(OUT, "validation_summary.json"), "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill

        wb = Workbook()
        all_ws = wb.active
        all_ws.title = "All_USDT_Pairs"
        active_ws = wb.create_sheet("Active_Spot_USDT")

        for ws, rows in ((all_ws, all_rows), (active_ws, active_rows)):
            ws.append(fields)
            for row in rows:
                ws.append([row[k] for k in fields])
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F4E78")
            for col in ws.columns:
                letter = col[0].column_letter
                width = max(len(str(cell.value or "")) for cell in col) + 2
                ws.column_dimensions[letter].width = min(max(width, 14), 48)

        summary_ws = wb.create_sheet("Summary")
        for key, value in summary.items():
            summary_ws.append([key, json.dumps(value, ensure_ascii=False) if isinstance(value, (dict, list)) else value])
        summary_ws.column_dimensions["A"].width = 38
        summary_ws.column_dimensions["B"].width = 76
        wb.save(os.path.join(OUT, "binance_spot_usdt_validation.xlsx"))
    except ImportError as exc:
        raise RuntimeError("openpyxl is required to create the Excel report") from exc

    print(json.dumps(summary, ensure_ascii=False, indent=2))

if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
