#!/usr/bin/env python3
"""Apollo first pull — Steel & Vehicles CRM.

Target: companies running light-vehicle / moto fleets (dairy, food,
fuel retail) whose depreciated fleets we can pitch to buy.
Danone, Centrale Laitier (FR + MA), Total and peers.

Flow per target: organizations/search -> best hit ->
organizations/enrich -> crm_accounts payload (kind=prospect,
segment="fleet-vehicles"). Free-plan Apollo keys only get
organizations/* endpoints — people endpoints are plan-blocked and
simply skipped.

Usage:
    export APOLLO_API_KEY=...
    python apollo_pull.py                 # write apollo_steel_vehicles.json
    python apollo_pull.py --import        # also POST to /api/crm/accounts
                                          # (needs LOTUS_API_URL + LOTUS_TOKEN)
"""

import argparse
import json
import os
import sys
import time
import urllib.request
import urllib.error
from pathlib import Path

APOLLO = "https://api.apollo.io/api/v1"
INDUSTRY_ID = "ind-steel-vehicles"
OUT = Path(__file__).with_name("apollo_steel_vehicles.json")

# (queries, country_hint, note) — curated fleet-heavy targets, FR/MA focus.
# queries are tried in order until a country-matching org appears.
TARGETS = [
    (["Danone"], "France", "multinational dairy — large FR/MA fleet"),
    (["Centrale Laitière", "Centrale Laitiere"], "France", "major French dairy collector"),
    (["Centrale Laitière Maroc", "Centrale Laitiere Maroc", "CLM"], "Morocco", "Moroccan dairy collector"),
    (["Nestlé France", "Nestle France", "Nestlé"], "France", "food major — distribution fleet"),
    (["Lactalis"], "France", "world dairy leader — FR HQ"),
    (["Bel Fromages", "Fromageries Bel", "Bel"], "France", "fromageries Bel — FR"),
    (["Sodiaal"], "France", "French dairy cooperative"),
    (["Candia"], "France", "Lactalis consumer dairy brand"),
    (["Lesieur", "Lesieur Cristal"], "France", "French oil group — logistics fleet"),
    (["Andros"], "France", "French food group"),
    (["TotalEnergies Marketing France", "TotalEnergies France", "Total France"], "France", "fuel retail — moto/light fleet"),
    (["Total Maroc", "Total Energies Maroc", "Total Maroc SA"], "Morocco", "fuel distribution MA"),
    (["Carrefour Maroc", "Carrefour"], "Morocco", "retail distribution fleet"),
    (["Auchan Maroc", "Auchan"], "Morocco", "retail distribution fleet"),
    (["BIM Maroc", "BIM"], "Morocco", "cash & carry distribution"),
    (["Marjane", "Marjane Holding"], "Morocco", "Moroccan retail group — fleet"),
    (["Nesto", "Nesto Maroc"], "Morocco", "Moroccan food company — fleet"),
    (["Delassus", "Delassus Groupe"], "Morocco", "Moroccan agro group — fleet"),
    (["Pepsico Maroc", "PepsiCo France"], None, "beverage distribution fleet"),
]


def apollo(path, body):
    req = urllib.request.Request(
        APOLLO + path,
        data=json.dumps(body).encode(),
        method="POST",
    )
    req.add_header("Content-Type", "application/json")
    req.add_header("x-api-key", os.environ["APOLLO_API_KEY"])
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.loads(r.read() or b"{}"), r.status
    except urllib.error.HTTPError as e:
        return {"error": e.read().decode()[:400], "code": e.code}, e.code


def best_org(query, country):
    res, code = apollo("/organizations/search", {
        "q_organization_name": query, "per_page": 10,
    })
    orgs = res.get("organizations") or res.get("accounts") or []
    if not orgs:
        return None, res
    # country hint filter first (kills Bell-Canada-for-Bel style collisions),
    # then name-keyword overlap, then size.
    def score(o):
        c = (o.get("country") or "")
        if country and c and country.lower() not in c.lower() and c.lower() not in country.lower():
            return 100
        qk = [w for w in query.lower().replace("é", "e").split() if len(w) > 2]
        name = (o.get("name") or "").lower()
        overlap = sum(1 for w in qk if w in name)
        return -overlap * 10 - (o.get("estimated_num_employees") or 0) / 1e6
    orgs.sort(key=score)
    return orgs[0], res


def enrich(org):
    domain = org.get("primary_domain") or ""
    if not domain:
        return org
    time.sleep(0.4)  # be polite to the free tier
    res, _ = apollo("/organizations/enrich", {"domain": domain})
    full = res.get("organization") or {}
    return {**org, **{k: v for k, v in full.items() if v not in (None, "", [])}}


def to_account(org, note):
    name = (org.get("name") or "").strip()
    if not name:
        return None
    domain = org.get("primary_domain") or org.get("website_url") or ""
    phone = org.get("primary_phone", {})
    phone = phone.get("sanitized_number") if isinstance(phone, dict) else (org.get("phone") or "")
    employees = org.get("estimated_num_employees")
    revenue = org.get("annual_revenue_printed") or org.get("annual_revenue")
    return {
        "industryId": INDUSTRY_ID,
        "kind": "prospect",
        "segment": "fleet-vehicles",
        "name": name[:200],
        "typeDetail": "Fleet operator — moto/light-vehicle fleet",
        "city": (org.get("city") or "")[:120],
        "region": (org.get("state") or "")[:120],
        "country": (org.get("country") or "")[:80],
        "phone": str(phone or "")[:120],
        "email": "",
        "website": domain[:200],
        "contactName": "",
        "priority": 2,
        "status": "new",
        "qualification": note[:500],
        "notes": "Apollo pull — depreciated moto/light fleet purchase pitch. "
                 "Target: fleet renewal cycle.",
        "flags": {"apollo_pull": "steel-vehicles-v1", "target": "moto-fleet"},
        "metrics": {
            "employees": employees,
            "annualRevenue": revenue,
            "foundedYear": org.get("founded_year"),
        },
        "source": "apollo",
        "sourceUrl": f"https://app.apollo.io/#/organizations/{org.get('id')}",
        "externalRef": org.get("id") or "",
        "apolloOrgId": org.get("id") or "",
        "enrichment": org,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--import", dest="do_import", action="store_true",
                    help="POST resulting accounts to /api/crm/accounts")
    args = ap.parse_args()

    if "APOLLO_API_KEY" not in os.environ:
        sys.exit("APOLLO_API_KEY required")

    accounts, misses = [], []
    for queries, country, note in TARGETS:
        org, raw = None, {}
        used = None
        for query in queries:
            org, raw = best_org(query, country)
            if org:
                used = query
                break
            time.sleep(0.3)
        if not org:
            misses.append("/".join(queries))
            print(f"-- {'/'.join(queries)}: no org hit")
            continue
        org = enrich(org)
        acct = to_account(org, f"{note} (query: {used})")
        if acct:
            accounts.append(acct)
            print(f"++ {acct['name']} ({acct['country'] or '?'}) "
                  f"emp={acct['metrics'].get('employees')}")
        time.sleep(0.3)

    OUT.write_text(json.dumps(accounts, indent=2, ensure_ascii=False))
    print(f"\n{len(accounts)} accounts -> {OUT}")
    if misses:
        print("misses:", ", ".join(misses))

    if args.do_import:
        base = os.environ.get("LOTUS_API_URL", "").rstrip("/")
        token = os.environ.get("LOTUS_TOKEN")
        if not base or not token:
            sys.exit("--import needs LOTUS_API_URL + LOTUS_TOKEN")
        ok = 0
        for acct in accounts:
            req = urllib.request.Request(
                base + "/api/crm/accounts",
                data=json.dumps(acct).encode(), method="POST")
            req.add_header("Authorization", f"Bearer {token}")
            req.add_header("Content-Type", "application/json")
            try:
                urllib.request.urlopen(req, timeout=30)
                ok += 1
            except urllib.error.HTTPError as e:
                print(f"  !! {acct['name']}: {e.code} {e.read().decode()[:200]}")
        print(f"imported {ok}/{len(accounts)}")


if __name__ == "__main__":
    main()
