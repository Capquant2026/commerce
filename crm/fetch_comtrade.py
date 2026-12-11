#!/usr/bin/env python3
"""Pull HS 0207 chicken-meat trade data from the UN Comtrade public preview
API (no key needed, annual frequency).

Outputs crm/comtrade_0207.json:
  imports[country][year] = {value_usd, qty_kg, unit_usd_per_kg}
  morocco_exports[year][partner] = {value_usd, qty_kg}
"""
import json
import time
import urllib.request
from pathlib import Path

API = "https://comtradeapi.un.org/public/v1/preview/C/A/HS"
OUT = Path(__file__).parent / "comtrade_0207.json"

# UN M49 reporter codes
COUNTRIES = {
    "Angola": 24, "Benin": 204, "Congo (DRC)": 180,
    "Equatorial Guinea": 226, "Gabon": 266, "Ghana": 288,
    "Liberia": 430, "Senegal": 686, "Vietnam": 704,
    "Germany": 276, "United Kingdom": 826, "France": 251,
    "Netherlands": 528, "Spain": 724, "Italy": 380,
    "Poland": 616, "Denmark": 208, "Belgium": 56,
    "South Africa": 710, "Côte d'Ivoire": 384, "Nigeria": 566,
    "Morocco": 504,
}
YEARS = ["2023", "2024", "2025"]


def fetch(params):
    url = API + "?" + "&".join(f"{k}={v}" for k, v in params.items())
    for attempt in range(4):
        try:
            with urllib.request.urlopen(url, timeout=30) as r:
                d = json.loads(r.read())
            if "data" in d or d.get("count") == 0:
                return d
            # quota / error payload — back off and retry
            time.sleep(20 * (attempt + 1))
        except Exception as e:
            time.sleep(10 * (attempt + 1))
    return {"_error": "quota or fetch failed"}


def record(params):
    d = fetch(params)
    rows = d.get("data") or []
    if not rows:
        return None
    # the World aggregate row (partnerCode 0) already sums all partners —
    # using it avoids double-counting the per-partner breakdown rows
    world = [r for r in rows if r.get("partnerCode") == 0]
    use = world if world else rows
    val = sum(float(r.get("primaryValue") or r.get("cifvalue")
                    or r.get("tradeValue") or 0) for r in use)
    qty = sum(float(r.get("qty") or r.get("netWgt") or 0) for r in use)
    return {"value_usd": round(val, 2), "qty_kg": round(qty, 2),
            "unit_usd_per_kg": round(val / qty, 4) if qty else None,
            "rows": len(rows)}


def main():
    out = {"imports": {}, "morocco_exports": {}, "pulled": time.strftime("%Y-%m-%d")}
    for name, code in COUNTRIES.items():
        if name == "Morocco":
            continue
        series = {}
        for y in YEARS:
            rec = record({"reporterCode": code, "period": y,
                          "cmdCode": "0207", "flowCode": "M"})
            if rec:
                series[y] = rec
            time.sleep(2.0)
        if series:
            out["imports"][name] = series
            latest = series.get("2025") or series.get("2024") or {}
            print(f"{name}: {latest.get('value_usd')} USD / "
                  f"{latest.get('qty_kg')} kg @ {latest.get('unit_usd_per_kg')}")
        else:
            print(f"{name}: no data")

    # Morocco exports by partner, latest two years
    for y in ["2024", "2025"]:
        d = fetch({"reporterCode": 504, "period": y, "cmdCode": "0207",
                   "flowCode": "X"})
        partners = {}
        for r in d.get("data") or []:
            pc = r.get("partnerCode")
            partners[pc] = partners.get(pc, 0) + float(r.get("primaryValue") or r.get("cifvalue") or r.get("tradeValue") or 0)
        out["morocco_exports"][y] = dict(
            sorted(partners.items(), key=lambda kv: -kv[1])[:20])
        print(f"Morocco exports {y}: {len(partners)} partners")
        time.sleep(2.0)

    OUT.write_text(json.dumps(out, indent=1), encoding="utf-8")
    print("->", OUT)


if __name__ == "__main__":
    main()
