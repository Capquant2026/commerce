#!/usr/bin/env python3
"""Apollo org search+enrich for poultry-import prospects.

Free plan: organizations/search + organizations/enrich work; people
endpoints are plan-blocked. One enrich = 1 credit.

Usage:
    set APOLLO_API_KEY=...
    python apollo_importers.py [--enrich] [--country Ghana]

Writes crm/apollo_importers.json — one record per prospect with the
best Apollo org match (or null) plus the enrich payload when run with
--enrich.
"""
import argparse
import json
import os
import sys
import time
import urllib.request
import urllib.error
from pathlib import Path

API = "https://api.apollo.io/api/v1"
KEY = os.environ.get("APOLLO_API_KEY", "")
OUT = Path(__file__).parent / "apollo_importers.json"

# (country, company name as found in shipment directories / web)
PROSPECTS = [
    # ── Africa ──
    ("Ghana", "Trust Link Ventures"),
    ("Ghana", "Perez Frozen Foods"),
    ("Ghana", "May Awurade Adom Ventures"),
    ("Ghana", "Izako Ltd"),
    ("Ghana", "Labianca Company"),
    ("Ghana", "EMB Foods"),
    ("Ghana", "Kwatsons"),
    ("Ghana", "Procus Ghana"),
    ("Ghana", "Park Agrotech"),
    ("Ghana", "ASA Group Ghana"),
    ("Gabon", "SIPAGEL"),
    ("Gabon", "Royal Gel Gabon"),
    ("Gabon", "Supergel Gabon"),
    ("Gabon", "Société Alimentaire de la Nomba"),
    ("Gabon", "Mandji Gel"),
    ("Benin", "MAZ SARL"),
    ("Benin", "Group Pêcherie"),
    ("Benin", "Société Azar Jean"),
    ("Benin", "Fregil Foods"),
    ("Benin", "PEDSAL"),
    ("Benin", "SHB Huileries du Bénin"),
    ("Benin", "Fresh Frozen Food"),
    ("Liberia", "TRH Trading"),
    ("Liberia", "Noridane Foods"),
    ("Liberia", "Fresh Frozen Foods Liberia"),
    ("Liberia", "Resilient Asia"),
    ("Liberia", "Maryland Trading Corporation"),
    ("Liberia", "Avalon Commerce"),
    ("Equatorial Guinea", "Pegasos Supermercados"),
    ("Equatorial Guinea", "EGTC Equatorial Guinea Trading"),
    ("Equatorial Guinea", "Steff Trading"),
    ("Congo (DRC)", "Prima Market Congo"),
    ("Congo (DRC)", "Congolaise des Mousses et Plastique"),
    ("Congo (DRC)", "Iberdigest"),
    ("Congo (DRC)", "LaBianca SARL Kinshasa"),
    ("Angola", "Alimenta Angola"),
    ("Angola", "Angoalissar"),
    ("Angola", "Carrinho Group"),
    ("Angola", "AP Foods Angola"),
    ("Angola", "Fresh Frozen Food Angola"),
    ("Angola", "Deskontão"),
    ("Senegal", "SEN ALIM"),
    ("Senegal", "Auchan Retail Sénégal"),
    ("Senegal", "SEDIMA"),
    ("Senegal", "Groupe PATISEN"),
    ("Senegal", "Agroline Sénégal"),
    # ── Vietnam ──
    ("Vietnam", "MM Mega Market Vietnam"),
    ("Vietnam", "ACE Foods Vietnam"),
    ("Vietnam", "Gourmet Foods Vietnam"),
    ("Vietnam", "VU THANH Import Export"),
    ("Vietnam", "Silvera Food Trading"),
    ("Vietnam", "Food Source International Vietnam"),
    ("Vietnam", "Annam Professional"),
    ("Vietnam", "Thanh Long Import Export"),
    ("Vietnam", "Quan Minh Import Export"),
    ("Vietnam", "Ha Long Foods"),
    ("Vietnam", "Hieu Phong Import Export"),
    ("Vietnam", "Nhat Lam Trading"),
]

# Europe: keyword discovery — top poultry-sector orgs per country, filtered
# downstream for importer/distributor fit.
EURO_KEYWORD_SEARCHES = [
    ("Netherlands", "poultry"), ("Germany", "poultry"),
    ("France", "poultry"), ("Spain", "poultry"),
    ("Poland", "poultry"), ("Denmark", "poultry"),
    ("Belgium", "poultry"), ("United Kingdom", "poultry"),
]
EURO_PER_COUNTRY = 12

# Apollo country names differ from ours
COUNTRY_MAP = {
    "Ghana": "Ghana", "Gabon": "Gabon", "Benin": "Benin",
    "Liberia": "Liberia", "Equatorial Guinea": "Equatorial Guinea",
    "Congo (DRC)": "Congo", "Angola": "Angola", "Senegal": "Senegal",
    "Vietnam": "Vietnam",
}


def call(method, path, payload=None):
    req = urllib.request.Request(
        API + path,
        data=json.dumps(payload).encode() if payload is not None else None,
        headers={"x-api-key": KEY, "Content-Type": "application/json",
                 "Cache-Control": "no-cache"},
        method=method,
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as e:
        body = e.read()[:300].decode("utf-8", "replace")
        return {"_error": f"HTTP {e.code}: {body}"}


def norm(s):
    return "".join(c for c in (s or "").lower() if c.isalnum())


def search_org(name, country):
    res = call("POST", "/organizations/search", {
        "q_organization_name": name,
        "organization_locations": [COUNTRY_MAP.get(country, country)],
        "per_page": 5,
    })
    orgs = res.get("organizations") or []
    if not orgs:
        # retry without location filter — Apollo's location matching is strict
        res = call("POST", "/organizations/search", {
            "q_organization_name": name, "per_page": 5})
        orgs = res.get("organizations") or []
    nn = norm(name)
    best, best_score = None, 0
    for o in orgs:
        on = norm(o.get("name"))
        # token overlap score
        ntoks = {t for t in name.lower().split() if len(t) > 2}
        otoks = set((o.get("name") or "").lower().split())
        score = len(ntoks & otoks) * 2
        if nn and (nn in on or on in nn):
            score += 5
        if (o.get("country") or "") == COUNTRY_MAP.get(country, country):
            score += 3
        if score > best_score:
            best, best_score = o, score
    return best if best_score >= 3 else (orgs[0] if orgs else None)


def enrich(domain_or_id):
    return call("GET", "/organizations/enrich?" +
                (f"domain={domain_or_id}" if "." in domain_or_id
                 else f"id={domain_or_id}"))


def slim(o):
    if not o:
        return None
    org = o.get("organization", o)
    keep = ["id", "name", "website_url", "primary_domain", "linkedin_url",
            "twitter_url", "phone", "primary_phone", "city", "state", "country",
            "industry", "keywords", "estimated_num_employees",
            "annual_revenue", "annual_revenue_printed", "founded_year",
            "short_description", "seo_description", "city", "postal_code",
            "raw_address", "owned_by_organization_id"]
    return {k: org.get(k) for k in keep if org.get(k) is not None}


def keyword_search(country, tag, per_page):
    res = call("POST", "/organizations/search", {
        "q_organization_keyword_tags": [tag],
        "organization_locations": [country],
        "per_page": per_page,
    })
    return res.get("organizations") or []


def importerish(o):
    """Keep orgs that look like importers/distributors/wholesalers/retail,
    drop pure producers, vets, media and associations."""
    text = " ".join(str(o.get(k) or "") for k in
                    ("name", "short_description", "seo_description", "industry")).lower()
    bad = ["association", "vet", "media", "magazine", "world poultry science",
           "poultry world", "expertise centre", "links", "journal", "fair",
           "exhibition", "university", "institute of", "research"]
    if any(b in text for b in bad):
        return False
    good = ["import", "export", "distribut", "wholesale", "trading",
            "foodservice", "retail", "cash", "group", "broiler", "meat",
            "poultry", "farm", "agro", "foods", "food "]
    return any(g in text for g in good)


def run_euro(records, args):
    for country, tag in EURO_KEYWORD_SEARCHES:
        if args.country and country != args.country:
            continue
        orgs = keyword_search(country, tag, EURO_PER_COUNTRY * 2)
        kept = 0
        for o in orgs:
            if kept >= EURO_PER_COUNTRY:
                break
            if not importerish(o):
                continue
            key = (country, o.get("name"))
            if any(r["country"] == country and r["name"] == o.get("name")
                   for r in records):
                continue
            rec = {"country": country, "name": o.get("name"),
                   "evidence": "apollo-keyword:poultry",
                   "apollo": slim(o), "enriched": None}
            if args.enrich:
                ekey = o.get("primary_domain") or o.get("id")
                enr = enrich(ekey)
                if enr.get("organization"):
                    rec["enriched"] = slim(enr)
                else:
                    rec["enrich_error"] = enr.get("_error") or enr.get("error")
                time.sleep(0.4)
            records.append(rec)
            kept += 1
            print(f"[euro] {country} | {o.get('name')} ({o.get('primary_domain')})")
        OUT.write_text(json.dumps(records, ensure_ascii=False, indent=1),
                       encoding="utf-8")
        time.sleep(0.4)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--enrich", action="store_true",
                    help="spend 1 credit/org on organizations/enrich")
    ap.add_argument("--country", help="only this country")
    ap.add_argument("--euro", action="store_true",
                    help="run the European keyword-discovery pass")
    args = ap.parse_args()
    if not KEY:
        sys.exit("APOLLO_API_KEY required")

    records = json.loads(OUT.read_text(encoding="utf-8")) if OUT.exists() else []
    have = {(r["country"], r["name"]) for r in records}

    for country, name in PROSPECTS:
        if args.country and country != args.country:
            continue
        existing = next((r for r in records
                         if r["country"] == country and r["name"] == name), None)
        if existing and (not args.enrich or existing.get("enriched")):
            continue
        rec = existing or {"country": country, "name": name,
                           "evidence": "volza-shipment",
                           "apollo": None, "enriched": None}
        if not rec.get("apollo"):
            org = search_org(name, country)
            if org:
                rec["apollo"] = slim(org)
                print(f"[search] {country} | {name} -> {org.get('name')} "
                      f"({org.get('primary_domain') or org.get('id')})")
            else:
                print(f"[search] {country} | {name} -> NO MATCH")
        if args.enrich and rec.get("apollo") and not rec.get("enriched"):
            org = rec["apollo"]
            key = org.get("primary_domain") or org.get("id")
            enr = enrich(key)
            if enr.get("organization"):
                rec["enriched"] = slim(enr)
                print(f"   [enrich] {name} ok")
            else:
                rec["enrich_error"] = enr.get("_error") or enr.get("error")
                print(f"   [enrich] {name} {rec['enrich_error']}")
            time.sleep(0.4)
        if existing is None:
            records.append(rec)
        OUT.write_text(json.dumps(records, ensure_ascii=False, indent=1),
                       encoding="utf-8")
        time.sleep(0.4)

    if args.euro:
        run_euro(records, args)

    matched = sum(1 for r in records if r.get("apollo"))
    print(f"\n{len(records)} prospects, {matched} matched -> {OUT}")


if __name__ == "__main__":
    main()
