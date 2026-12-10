# commerce

E-commerce workspace for the Lotus group — CRM data pipelines, sourcing
tools and catalog integrations. First vertical: the B2B trade CRM
(`agri` and `steel-vehicles` industries) backed by backend-api
`/api/crm/*` and surfaced in the dashboard `/ecom` workspace.

## Layout

```
crm/
  import_negoce.py            Excel -> crm_accounts importer (buyers/sellers)
  apollo_pull.py              Apollo org search+enrich -> crm_accounts payloads
  apollo_steel_vehicles.json  first Apollo pull (fleet-vehicle targets)
```

## CRM API contract (backend-api, Final-Lotus-Trading/backend)

Auth: `Authorization: Bearer <jwt>` — role gate `admin | super_admin |
rice | tech_manager`. Base: `{API}/api/crm`.

| Method | Path | Purpose |
|---|---|---|
| GET | `/industries` | industry master (agri, steel-vehicles) |
| GET | `/accounts?industryId=&kind=&q=` | list companies |
| POST | `/accounts` | create account |
| GET/PATCH/DELETE | `/accounts/{id}` | detail (+contacts+activities) / patch / delete |
| POST/DELETE | `/contacts`, `/contacts/{id}` | people on an account |
| GET/POST/DELETE | `/products`, `/products/{id}` | tradable catalog per industry |
| POST | `/activities` | note/call/email/meeting/task on an account |
| POST | `/apollo/organizations/search` | Apollo org search proxy |
| POST | `/apollo/organizations/enrich` | Apollo org enrich proxy (domain or name) |
| POST | `/apollo/people/search` | people search (paid plans only) |
| POST | `/apollo/people/enrich` | person match/enrich (paid plans only) |

Apollo key stays server-side (`APOLLO_API_KEY` env on backend-api) —
never in this repo, never in the dashboard.

## Scripts

### `crm/import_negoce.py` — Excel buyers/sellers -> agri CRM

Reads `CRM_Negoce_Maroc.xlsx` sheets `Acheteurs`, `Vendeurs`,
`Acheteurs Agro`, `Vendeurs Agro` (products sheets skipped by design)
and POSTs one account per row. Idempotent via `externalRef` (sheet ID).

```bash
export LOTUS_API_URL=https://<backend>
export LOTUS_TOKEN=<jwt>            # or LOTUS_EMAIL + LOTUS_PASSWORD
python crm/import_negoce.py "CRM_Negoce_Maroc (1).xlsx" --dry-run
python crm/import_negoce.py "CRM_Negoce_Maroc (1).xlsx"
```

### `crm/apollo_pull.py` — steel-vehicles first pull

Curated fleet-operator targets (Danone, Lactalis, Sodiaal, TotalEnergies,
Marjane, BIM, Delassus…) -> `organizations/search` -> `organizations/enrich`
-> account payloads. Free-plan keys only get `organizations/*` — people
endpoints are plan-blocked and skipped.

```bash
export APOLLO_API_KEY=...
python crm/apollo_pull.py            # writes apollo_steel_vehicles.json
python crm/apollo_pull.py --import   # also POSTs to /api/crm/accounts
```

## Business vertical isolation

Every account/product carries `industryId` (`ind-agri`,
`ind-steel-vehicles`). All list endpoints filter by it; the dashboard
`/ecom` sidebar scopes views per industry. Agri imports never write
steel-vehicles rows and vice versa.
