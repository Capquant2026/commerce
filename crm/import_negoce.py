#!/usr/bin/env python3
"""Import CRM_Negoce_Maroc.xlsx buyers/sellers into the Lotus Ecom CRM.

Reads the four prospect sheets (Acheteurs, Vendeurs, Acheteurs Agro,
Vendeurs Agro) and POSTs one crm_accounts row per line to
/api/crm/accounts. Products sheets are intentionally skipped — the
product catalog imports separately.

Usage:
    export LOTUS_API_URL=https://api.example.com
    export LOTUS_TOKEN=<jwt>            # or LOTUS_EMAIL/LOTUS_PASSWORD to login
    export APOLLO_API_KEY=...           # optional, not used by this script
    python import_negoce.py "CRM_Negoce_Maroc (1).xlsx" --dry-run
    python import_negoce.py "CRM_Negoce_Maroc (1).xlsx"

Env:
    LOTUS_API_URL   backend base, e.g. https://api.lotus... (required)
    LOTUS_TOKEN     bearer JWT (required unless LOTUS_EMAIL set)
    LOTUS_EMAIL / LOTUS_PASSWORD  used to POST /api/auth/login when no token
"""

import argparse
import json
import os
import sys
import urllib.request
import urllib.error

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl required: pip install openpyxl")

AGRI_INDUSTRY_ID = "ind-agri"

# sheet name -> (kind, segment_source_col, type_col)
SHEETS = {
    "Acheteurs":      ("buyer",  "Type de prospect", "Type de prospect"),
    "Vendeurs":       ("seller", "Type",             "Type"),
    "Acheteurs Agro": ("buyer",  "Type d'achat",     "Catégorie (MP / PF)"),
    "Vendeurs Agro":  ("seller", "Type de vendeur",  "Type de vendeur"),
}

STATUS_MAP = {
    "à contacter": "new",
    "a contacter": "new",
    "contacté": "contacted",
    "contacte": "contacted",
    "qualifié": "qualified",
    "qualifie": "qualified",
    "négociation": "negotiating",
    "negociation": "negotiating",
    "gagné": "won",
    "gagne": "won",
    "perdu": "lost",
}


def norm(s):
    return " ".join(str(s).split()) if s is not None else ""


def col(row, header, headers):
    """Return cell value for a header name (first match)."""
    if header not in headers:
        return None
    i = headers.index(header)
    return row[i] if i < len(row) else None


def to_priority(v):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return 3


def map_status(v):
    key = norm(v).lower()
    for k, out in STATUS_MAP.items():
        if k in key:
            return out
    return "new" if not key else "contacted"


def api(method, path, token, body=None):
    url = os.environ["LOTUS_API_URL"].rstrip("/") + path
    data = json.dumps(body).encode() if body is not None else None
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Authorization", f"Bearer {token}")
    req.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.loads(r.read() or b"{}")
    except urllib.error.HTTPError as e:
        detail = e.read().decode()[:300]
        raise RuntimeError(f"{method} {path} -> {e.code}: {detail}")


def login():
    email = os.environ.get("LOTUS_EMAIL")
    pw = os.environ.get("LOTUS_PASSWORD")
    if not email or not pw:
        sys.exit("Set LOTUS_TOKEN or LOTUS_EMAIL+LOTUS_PASSWORD")
    url = os.environ["LOTUS_API_URL"].rstrip("/") + "/api/auth/login"
    req = urllib.request.Request(
        url,
        data=json.dumps({"email": email, "password": pw}).encode(),
        method="POST",
    )
    req.add_header("Content-Type", "application/json")
    with urllib.request.urlopen(req, timeout=30) as r:
        res = json.loads(r.read())
    token = res.get("accessToken") or res.get("token")
    if not token:
        sys.exit(f"login failed: {res}")
    return token


def parse_location(raw):
    """'Ville / Région' or 'Localisation' free text -> city, region."""
    s = norm(raw)
    if not s:
        return "", ""
    parts = [p.strip() for p in s.replace("/", ",").split(",") if p.strip()]
    if len(parts) >= 2:
        return parts[0], ", ".join(parts[1:])
    return parts[0], ""


def product_flags(row, headers):
    """Ovin/Bovin/Poulet/Dinde columns -> flags json."""
    flags = {}
    for h in ("Ovin", "Bovin", "Poulet", "Dinde", "Poussins / dindonneaux"):
        v = col(row, h, headers)
        if v is not None and norm(v):
            flags[h.lower().replace(" ", "_").replace("/", "_")] = norm(v)
    return flags


def sheet_rows(ws):
    rows = list(ws.iter_rows(values_only=True))
    # header row = first row containing 'ID' or 'Société'/'Entreprise'
    hi = None
    for i, r in enumerate(rows[:8]):
        vals = [norm(c) for c in r]
        if "ID" in vals and any(v in ("Société", "Entreprise", "Vendeur / entreprise") for v in vals):
            hi = i
            break
    if hi is None:
        return [], []
    headers = [norm(c) for c in rows[hi]]
    return headers, rows[hi + 1 :]


def build_account(sheet, kind, seg_col, type_col, headers, row):
    name = norm(col(row, "Société", headers) or col(row, "Vendeur / entreprise", headers)
               or col(row, "Entreprise", headers))
    if not name or name.lower().startswith("id"):
        return None

    city, region = parse_location(
        col(row, "Ville / Région", headers) or col(row, "Localisation", headers)
    )
    phone = norm(col(row, "Téléphone", headers))
    email = norm(col(row, "Email", headers))
    website = norm(col(row, "Site web", headers))
    priority = to_priority(col(row, "Priorité (1 = haute)", headers))
    status_raw = norm(col(row, "Statut CRM", headers))
    seg = norm(col(row, seg_col, headers)) or norm(col(row, type_col, headers))
    type_detail = norm(col(row, type_col, headers))
    notes_parts = []
    for h in ("Qualification / notes commerciales", "Notes de qualification",
              "Statut / notes de qualification", "Commentaires"):
        v = norm(col(row, h, headers))
        if v:
            notes_parts.append(v)
    contact = norm(col(row, "Dirigeant / contact public", headers)
                   or col(row, "Contact public (tél. / email)", headers)
                   or col(row, "Interlocuteur achats", headers))

    return {
        "industryId": AGRI_INDUSTRY_ID,
        "kind": kind,
        "name": name[:200],
        "typeDetail": (type_detail or seg)[:200],
        "segment": seg[:120],
        "city": city[:120],
        "region": region[:120],
        "country": "MA",
        "phone": phone[:120],
        "email": email[:200],
        "website": website[:200],
        "contactName": contact[:200],
        "priority": priority,
        "status": map_status(status_raw),
        "qualification": notes_parts[0][:500] if notes_parts else "",
        "notes": "\n".join(notes_parts[1:])[:2000],
        "flags": product_flags(row, headers),
        "metrics": {},
        "source": "excel:CRM_Negoce_Maroc",
        "sourceUrl": norm(col(row, "Lien source", headers))[:500],
        "externalRef": norm(col(row, "ID", headers))[:80],
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx", help="path to CRM_Negoce_Maroc.xlsx")
    ap.add_argument("--dry-run", action="store_true", help="print payloads, POST nothing")
    ap.add_argument("--only", help="comma list of sheet names to import")
    args = ap.parse_args()

    if not args.dry_run and "LOTUS_API_URL" not in os.environ:
        sys.exit("LOTUS_API_URL required (or use --dry-run)")

    wb = openpyxl.load_workbook(args.xlsx, read_only=True, data_only=True)
    token = None if args.dry_run else (os.environ.get("LOTUS_TOKEN") or login())

    # existing externalRefs for idempotent re-runs
    existing = set()
    if token:
        res = api("GET", "/api/crm/accounts?industryId=" + AGRI_INDUSTRY_ID, token)
        existing = {a.get("externalRef") for a in res.get("items", []) if a.get("externalRef")}

    total = created = skipped = 0
    for sheet_name, (kind, seg_col, type_col) in SHEETS.items():
        if args.only and sheet_name not in args.only.split(","):
            continue
        if sheet_name not in wb.sheetnames:
            print(f"!! sheet '{sheet_name}' missing, skipped", file=sys.stderr)
            continue
        headers, rows = sheet_rows(wb[sheet_name])
        print(f"== {sheet_name}: {len(rows)} rows")
        for row in rows:
            acct = build_account(sheet_name, kind, seg_col, type_col, headers, row)
            if not acct:
                continue
            total += 1
            ref = acct["externalRef"]
            if ref and ref in existing:
                skipped += 1
                continue
            if args.dry_run:
                print(json.dumps({k: acct[k] for k in ("externalRef", "name", "kind", "city", "phone")}, ensure_ascii=False))
                continue
            try:
                api("POST", "/api/crm/accounts", token, acct)
                created += 1
                existing.add(ref)
            except RuntimeError as e:
                print(f"  !! {acct['name']}: {e}", file=sys.stderr)

    print(f"\nDone: {total} parsed, {created} created, {skipped} already present"
          + (" (dry-run)" if args.dry_run else ""))


if __name__ == "__main__":
    main()
