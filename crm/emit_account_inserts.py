#!/usr/bin/env python3
"""Emit crm_accounts INSERT statements from the negoce Excel.

Used to seed the CRM before the API account-create fix is deployed —
pipe the output into psql. Reuses import_negoce's parsing so the rows
are identical to what POST /api/crm/accounts would have stored.

    python emit_account_inserts.py "CRM_Negoce_Maroc (1).xlsx" > seed.sql
    kubectl exec -i -n infra postgres-0 -- psql -U $POSTGRES_USER -d $POSTGRES_DB < seed.sql
"""
import json
import sys
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import import_negoce as imp  # noqa: E402

import openpyxl  # noqa: E402

COLS = (
    "id", "industry_id", "segment", "kind", "name", "type_detail", "city",
    "region", "country", "phone", "email", "website", "contact_name",
    "contact_title", "priority", "status", "qualification", "notes",
    "flags", "metrics", "source", "source_url", "external_ref",
    "apollo_org_id", "enrichment",
)


def q(v):
    if v is None:
        return "NULL"
    return "'" + str(v).replace("'", "''") + "'"


def jq(v):
    return q(json.dumps(v or {}, ensure_ascii=False)) + "::jsonb"


def main():
    xlsx = sys.argv[1]
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    n = 0
    for sheet_name, (kind, seg_col, type_col) in imp.SHEETS.items():
        if sheet_name not in wb.sheetnames:
            continue
        headers, rows = imp.sheet_rows(wb[sheet_name])
        for row in rows:
            acct = imp.build_account(sheet_name, kind, seg_col, type_col, headers, row)
            if not acct:
                continue
            acct["id"] = str(uuid.uuid4())
            acct.setdefault("apolloOrgId", "")
            acct.setdefault("enrichment", {})
            vals = []
            for c in COLS:
                key = {
                    "industry_id": "industryId", "type_detail": "typeDetail",
                    "contact_name": "contactName", "contact_title": "contactTitle",
                    "source_url": "sourceUrl", "external_ref": "externalRef",
                    "apollo_org_id": "apolloOrgId",
                }.get(c, c)
                v = acct.get(key)
                if c in ("flags", "metrics", "enrichment"):
                    vals.append(jq(v))
                elif isinstance(v, int):
                    vals.append(str(v))
                else:
                    # API path stores Go zero-values: empty string, never NULL
                    vals.append(q("" if v is None else v))
            print(
                "INSERT INTO crm_accounts (" + ", ".join(COLS) + ") VALUES ("
                + ", ".join(vals) + ") ON CONFLICT (id) DO NOTHING;"
            )
            n += 1
    print(f"-- {n} accounts", file=sys.stderr)


if __name__ == "__main__":
    main()
