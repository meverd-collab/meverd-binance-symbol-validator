#!/usr/bin/env python3
import csv
import json
import os
import sys
import urllib.request
from collections import Counter
from datetime import datetime, timezone

INPUT = "data/symbols.txt"
OUT = "output"
ENDPOINTS = [
    "https://data-api.binance.vision/api/v3/exchangeInfo",
    "https://api.binance.com/api/v3/exchangeInfo",
    "https://api1.binance.com/api/v3/exchangeInfo",
    "https://api2.binance.com/api/v3/exchangeInfo",
]

def load_symbols():
    if not os.path.exists(INPUT):
        raise FileNotFoundError(f"Missing {INPUT}; add one base ticker per line.")
    raw = []
    with open(INPUT, encoding="utf-8-sig") as f:
        for line in f:
            value = line.split("#", 1)[0].strip().upper()
            if value:
                if value.endswith("USDT"):
                    value = value[:-4]
                raw.append(value)
    if not raw:
        raise ValueError(f"{INPUT} contains no symbols.")
    counts = Counter(raw)
    unique = list(dict.fromkeys(raw))
    duplicates = [{"base_symbol": s, "input_occurrences": n, "extra_duplicates": n-1}
                  for s, n in counts.items() if n > 1]
    return raw, unique, duplicates

def fetch_exchange_info():
    errors = []
    for endpoint in ENDPOINTS:
        try:
            req = urllib.request.Request(endpoint, headers={"User-Agent": "MEVERD-Binance-Symbol-Validator/1.0"})
            with urllib.request.urlopen(req, timeout=30) as response:
                payload = json.loads(response.read().decode("utf-8"))
            if not isinstance(payload.get("symbols"), list):
                raise ValueError("Unexpected exchangeInfo response")
            return endpoint, payload["symbols"]
        except Exception as exc:
            errors.append(f"{endpoint}: {exc}")
    raise RuntimeError("All Binance metadata endpoints failed: " + " | ".join(errors))

def main():
    raw, unique, duplicates = load_symbols()
    endpoint, markets = fetch_exchange_info()
    usdt_markets = {m.get("symbol"): m for m in markets if m.get("quoteAsset") == "USDT"}
    rows = []
    for base in unique:
        pair = base + "USDT"
        market = usdt_markets.get(pair)
        if market is None:
            status = "PAIR_NOT_FOUND"
            market_status = ""
            spot_allowed = ""
            exchange_base = ""
        else:
            market_status = market.get("status", "")
            spot_allowed = market.get("isSpotTradingAllowed", False)
            exchange_base = market.get("baseAsset", "")
            status = ("ACTIVE_SPOT_USDT" if market_status == "TRADING" and spot_allowed is True
                      else "INACTIVE_OR_NOT_SPOT")
        rows.append({
            "base_symbol": base, "usdt_pair": pair, "validation": status,
            "binance_market_status": market_status, "spot_trading_allowed": spot_allowed,
            "base_asset_from_exchange": exchange_base, "input_occurrences": raw.count(base)
        })

    os.makedirs(OUT, exist_ok=True)
    csv_path = os.path.join(OUT, "binance_spot_usdt_validation.csv")
    fields = list(rows[0].keys()) if rows else ["base_symbol", "usdt_pair", "validation"]
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)

    counts = Counter(r["validation"] for r in rows)
    summary = {
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "metadata_endpoint": endpoint,
        "input_row_count": len(raw),
        "unique_symbols": len(unique),
        "duplicate_extra_occurrences": sum(d["extra_duplicates"] for d in duplicates),
        "active_spot_usdt": counts["ACTIVE_SPOT_USDT"],
        "inactive_or_not_spot": counts["INACTIVE_OR_NOT_SPOT"],
        "pair_not_found": counts["PAIR_NOT_FOUND"],
        "market_data_only": True, "candles_requested": False, "orders_placed": False
    }
    with open(os.path.join(OUT, "validation_summary.json"), "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        wb = Workbook()
        ws = wb.active
        ws.title = "Validation"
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
            ws.column_dimensions[letter].width = min(max(max(len(str(c.value or "")) for c in col) + 2, 14), 36)

        dup = wb.create_sheet("Duplicates")
        dup_fields = ["base_symbol", "input_occurrences", "extra_duplicates"]
        dup.append(dup_fields)
        for d in duplicates:
            dup.append([d[k] for k in dup_fields])
        dup.freeze_panes = "A2"
        dup.auto_filter.ref = dup.dimensions

        sm = wb.create_sheet("Summary")
        for k, v in summary.items():
            sm.append([k, v])
        sm.column_dimensions["A"].width = 34
        sm.column_dimensions["B"].width = 70
        wb.save(os.path.join(OUT, "binance_spot_usdt_validation.xlsx"))
    except ImportError:
        raise RuntimeError("openpyxl is required to create the Excel report")

    print(json.dumps(summary, ensure_ascii=False, indent=2))

if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
