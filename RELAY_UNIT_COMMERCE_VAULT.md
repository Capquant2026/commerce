# Relay to dev — CRM storage moves to the LOTUS Unit (Commerce vault)

**From:** unit-server-api builder
**Date:** 2026-12-17
**Repo:** commerce
**Status:** API built + tested (6/6 incl. cascade + hard delete). Deploy pending unit reconnect — wire consumers now, it goes live when the unit is reachable.

## What changed

CRM storage leaves backend-api Postgres. The **LOTUS Unit**
(`desktop-v7vafot`, tailnet-only) hosts a dedicated **Commerce vault** —
its own section, NOT mixed with user drive vaults or email. The unit is
the source of truth: no server-side copy, no fallback, hard deletes.

## Endpoint

```
Base:  http://100.64.204.11:8000
Auth:  Authorization: Bearer <UNIT_API_KEY>   ← env only, NEVER commit
```

## Data model (mirrors /api/crm/* cascade)

```
industries (master: agri, steel-vehicles — auto-seeded)
  └─ accounts (industryId, kind=buyer|seller, name, data{...})
       ├─ contacts (accountId, kind, name, data{...})
       └─ activities (accountId, kind=note|call|email|meeting|task, data{...})
products (industryId, name, data{...})
```

Storage: one SQLite DB on the unit (`C:\Commerce\commerce.db`) + room for
attachments later. Entities keep arbitrary fields inside `data` — the
indexed columns (`industryId`, `accountId`, `kind`, `name`) drive the
cascade filters.

## API surface

| Call | Shape |
|---|---|
| `GET /commerce/sections` | `[{name, count}]` per section |
| `GET /commerce/stats` | db size + entity count |
| `GET /commerce/{section}?industryId=&accountId=&kind=&q=` | list, newest first |
| `POST /commerce/{section}` | `{data:{...}, industryId?, accountId?, kind?, name?}` → `{id}` |
| `GET /commerce/{section}/{id}` | full entity |
| `PATCH /commerce/{section}/{id}` | merge `data` + indexed fields |
| `DELETE /commerce/{section}/{id}` | **hard delete — permanent** |

`{section}` ∈ `industries | accounts | contacts | products | activities`.

## Semantics to honor

- **Hard delete**: `DELETE` removes the row from the unit's DB — confirm
  dialogs in UI, no undo.
- **Offline = error, not fallback**: surface "unit unreachable"; never
  write CRM data to backend Postgres as a shadow copy.
- **Apollo** stays server-side (`APOLLO_API_KEY` on backend-api) — only
  CRM *storage* moves; enrichment proxies keep working unchanged.
- Migration: existing Postgres CRM rows need a one-time export → import
  into `/commerce/*` (script TBD once unit is live). Until then backend
  `/api/crm/*` stays the live path — this is additive, not a cutover.

## Asks

1. backend-api: add `UNIT_API_URL`/`UNIT_API_KEY` envs; stand up `/api/crm/*`
   handlers that proxy to `/commerce/*` (or repoint consumers directly).
2. Dashboard `/ecom`: no contract change needed if backend keeps the same
   `/api/crm/*` shape — prefer that.
3. Confirm the `user`→vault mapping isn't needed here (commerce vault is
   shared, not per-user — flag if you need per-user CRM scoping).

Questions → usual relay channel.
