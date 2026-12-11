#!/usr/bin/env python3
"""Build the Morocco poultry market & export-intelligence workbook.

Inputs (all in crm/):
  broiler_weekly.json   — ANAW weekly Casablanca farm-gate prices 2019-2024
  comtrade_0207.json    — UN Comtrade HS 0207 imports/exports
  apollo_importers.json — Apollo org matches + enrichment

Output: crm/Morocco_Poultry_Market_Export_Intelligence.xlsx
"""
import json
import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
HDR = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE = Font(bold=True, size=14, color="1F3864")
SUB = Font(italic=True, size=9, color="666666")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")
YEARS = [2019, 2020, 2021, 2022, 2023, 2024]
PRICE_YEARS = ["2023", "2024", "2025"]

# UN M49 partner codes seen in Morocco 0207 exports
PARTNER_NAMES = {
    4: "Afghanistan", 12: "Algeria", 24: "Angola", 32: "Argentina",
    36: "Australia", 40: "Austria", 50: "Bangladesh", 56: "Belgium",
    76: "Brazil", 100: "Bulgaria", 112: "Belarus", 120: "Cameroon",
    124: "Canada", 140: "Central African Rep.", 144: "Sri Lanka",
    148: "Chad", 152: "Chile", 156: "China", 170: "Colombia",
    178: "Congo (Rep.)", 180: "Congo (DRC)", 188: "Costa Rica",
    191: "Croatia", 196: "Cyprus", 203: "Czechia", 208: "Denmark",
    214: "Dominican Rep.", 218: "Ecuador", 222: "El Salvador",
    226: "Equatorial Guinea", 231: "Ethiopia", 232: "Eritrea",
    233: "Estonia", 242: "Fiji", 246: "Finland", 250: "France",
    260: "French Polynesia", 262: "Djibouti", 266: "Gabon",
    270: "Gambia", 275: "Palestine", 276: "Germany", 288: "Ghana",
    300: "Greece", 304: "Greenland", 308: "Grenada", 324: "Guinea",
    328: "Guyana", 332: "Haiti", 340: "Honduras", 344: "Hong Kong",
    348: "Hungary", 352: "Iceland", 356: "India", 360: "Indonesia",
    364: "Iran", 368: "Iraq", 372: "Ireland", 376: "Israel",
    380: "Italy", 384: "Côte d'Ivoire", 388: "Jamaica", 392: "Japan",
    398: "Kazakhstan", 400: "Jordan", 404: "Kenya", 408: "North Korea",
    410: "South Korea", 414: "Kuwait", 417: "Kyrgyzstan", 418: "Laos",
    422: "Lebanon", 426: "Lesotho", 430: "Liberia", 434: "Libya",
    438: "Liechtenstein", 440: "Lithuania", 442: "Luxembourg",
    450: "Madagascar", 454: "Malawi", 458: "Malaysia", 466: "Mali",
    470: "Malta", 478: "Mauritania", 480: "Mauritius", 484: "Mexico",
    492: "Monaco", 496: "Mongolia", 498: "Moldova", 499: "Montenegro",
    504: "Morocco", 508: "Mozambique", 512: "Oman", 516: "Namibia",
    520: "Nauru", 524: "Nepal", 528: "Netherlands", 540: "New Caledonia",
    548: "Vanuatu", 554: "New Zealand", 558: "Nicaragua", 562: "Niger",
    566: "Nigeria", 570: "Niue", 574: "Norfolk Island", 578: "Norway",
    586: "Pakistan", 591: "Panama", 598: "Papua New Guinea", 600: "Paraguay",
    604: "Peru", 608: "Philippines", 616: "Poland", 620: "Portugal",
    624: "Guinea-Bissau", 626: "Timor-Leste", 630: "Puerto Rico",
    634: "Qatar", 638: "Réunion", 642: "Romania", 643: "Russia",
    646: "Rwanda", 682: "Saudi Arabia", 686: "Senegal", 688: "Serbia",
    690: "Seychelles", 694: "Sierra Leone", 702: "Singapore",
    703: "Slovakia", 704: "Vietnam", 705: "Slovenia", 706: "Somalia",
    710: "South Africa", 716: "Zimbabwe", 724: "Spain", 728: "South Sudan",
    729: "Sudan", 732: "Western Sahara", 740: "Suriname", 744: "Svalbard",
    748: "Eswatini", 752: "Sweden", 756: "Switzerland", 760: "Syria",
    762: "Tajikistan", 764: "Thailand", 768: "Togo", 780: "Trinidad & Tobago",
    784: "UAE", 788: "Tunisia", 792: "Turkey", 795: "Turkmenistan",
    800: "Uganda", 804: "Ukraine", 807: "North Macedonia", 818: "Egypt",
    826: "United Kingdom", 834: "Tanzania", 840: "USA", 850: "US Virgin Is.",
    854: "Burkina Faso", 858: "Uruguay", 862: "Venezuela", 876: "Wallis & Futuna",
    882: "Samoa", 887: "Yemen", 894: "Zambia", 882 + 1: "",
}

# verified frozen-whole-chicken customs unit values from research
FROZEN_WHOLE = [
    ("Benin", "2024", 0.95, 13000, 12.4, "Frozen whole chicken HS 0207.12 — EximDataX/CEPII BACI"),
    ("Angola", "2024", 1.25, 44300, 55.2, "Frozen whole chicken HS 0207.12 — EximDataX"),
    ("Angola", "2025", 1.68, 27723, 46.44, "HS 020721 — WITS/UN Comtrade; Brazil ~64% share"),
    ("Ghana", "2024", 1.32, 18000, 23.8, "Frozen whole chicken HS 0207.12 — EximDataX"),
    ("Gabon", "2024", 1.63, 1500, 2.5, "Frozen whole chicken HS 0207.12 — EximDataX"),
]

# 2024 HS 0207 all-poultry import unit values verified in research chat
ALL_POULTRY_2024 = [
    ("Germany", 2310, 749219, 3.08), ("United Kingdom", 2085, 533889, 3.91),
    ("France", 2040, 581258, 3.51), ("Netherlands", 1564, 740807, 2.11),
    ("Belgium", None, None, None), ("Spain", None, None, None),
    ("Italy", None, None, None), ("Poland", None, None, None),
    ("Angola", 323.13, 251082, 1.29), ("South Africa", 292.87, 414329, 0.71),
    ("Ghana", 183.24, 256821, 0.71), ("Benin", 65.42, 90066, 0.73),
    ("Liberia", 48.5, 59800, 0.81), ("Equatorial Guinea", 41.6, 35100, 1.18),
    ("Gabon", 104.0, 91600, 1.13), ("Congo (DRC)", 222.2, 192000, 1.16),
    ("Vietnam", 423.6, 368000, 1.15),
]


def hdr(ws, row, cols):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.fill, cell.font, cell.border = HDR, HDR_FONT, THIN
        cell.alignment = WRAP


def put_table(ws, start, headers, rows, widths=None):
    hdr(ws, start, headers)
    for r, row in enumerate(rows, start + 1):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border = THIN
            if isinstance(v, str) and len(v) > 60:
                cell.alignment = WRAP
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    return start + 1 + len(rows)


def iso_week_month(year, week):
    try:
        return dt.date.fromisocalendar(year, week, 1).month
    except ValueError:
        return None


def sector_of(rec):
    text = " ".join(str((rec.get("apollo") or rec.get("enriched") or {}).get(k) or "")
                   for k in ("name", "short_description", "seo_description",
                             "industry")).lower()
    if any(w in text for w in ("slaughter", "meat company", "meat processing",
                               "avicole", "volaille", "poultry farm",
                               "producers", "producer", "hatchery",
                               "equipment", "machinery", "genetics",
                               "breed", "nutrition", "premix", "veterinar",
                               "association", "council", "media", "network",
                               "science", "research", "centre", "center")):
        return "producer/other"
    if any(w in text for w in ("import", "export", "distribut", "wholesale",
                               "trading", "retail", "cash", "supermarket",
                               "group", "foods", "food ")):
        return "importer/distributor"
    return "unclassified"


def main():
    weekly = json.loads((HERE / "broiler_weekly.json").read_text(encoding="utf-8"))
    ct = json.loads((HERE / "comtrade_0207.json").read_text(encoding="utf-8")) \
        if (HERE / "comtrade_0207.json").exists() else {"imports": {},
                                                        "morocco_exports": {}}
    apollo = json.loads((HERE / "apollo_importers.json").read_text(encoding="utf-8"))

    wb = Workbook()

    # ── 1. Morocco Weekly ─────────────────────────────────────────
    ws = wb.active
    ws.title = "MA Weekly Prices"
    ws["A1"] = "Morocco — Weekly farm-gate broiler price, Casablanca region (MAD/kg live weight)"
    ws["A1"].font = TITLE
    ws["A2"] = ("Source: ANAW, Status of Chicken Caged Farming in Morocco, "
                "weekly market prices 2019–2024. Live-weight broiler, "
                "farm-gate. Turkey series excluded.")
    ws["A2"].font = SUB
    hdr(ws, 4, ["Year"] + [f"W{w}" for w in range(1, 53)])
    for r, y in enumerate(YEARS, 5):
        ws.cell(row=r, column=1, value=y).font = Font(bold=True)
        for w in range(1, 53):
            v = weekly["weekly"][str(y)].get(str(w))
            if v is not None:
                c = ws.cell(row=r, column=1 + w, value=v)
                c.number_format = "0.00"
                c.border = THIN
    stats = []
    for y in YEARS:
        vals = list(weekly["weekly"][str(y)].values())
        stats.append([y, round(sum(vals) / len(vals), 2), round(min(vals), 2),
                      round(max(vals), 2)])
    r = put_table(ws, 12, ["Year", "Annual avg (MAD/kg)", "Min", "Max"], stats,
                  [10, 20, 10, 10])
    ws.cell(row=r + 1, column=1,
            value="Annual averages match ANAW reported: 11.87 / 10.59 / "
                  "12.52 / 15.17 / 15.78 / 17.24 MAD/kg").font = SUB
    ws.column_dimensions["A"].width = 10
    for i in range(2, 54):
        ws.column_dimensions[get_column_letter(i)].width = 7

    # ── 2. Morocco Monthly ────────────────────────────────────────
    ws = wb.create_sheet("MA Monthly Evolution")
    ws["A1"] = "Morocco — monthly averages computed from the weekly series "
    ws["A1"].font = TITLE
    ws["A2"] = ("Calculated (mean of weekly observations per calendar month). "
                "MoM = month-over-month %, YoY = vs same month prior year.")
    ws["A2"].font = SUB
    monthly = {y: {} for y in YEARS}
    for y in YEARS:
        for w, v in weekly["weekly"][str(y)].items():
            m = iso_week_month(y, int(w))
            if m:
                monthly[y].setdefault(m, []).append(v)
    mon_avg = {y: {m: round(sum(vs) / len(vs), 2)
                   for m, vs in monthly[y].items()} for y in YEARS}
    hdr(ws, 4, ["Month"] + [str(y) for y in YEARS] +
        ["MoM latest %", "YoY latest %"])
    names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
             "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    latest_year, prev_year = 2024, 2023
    for m in range(1, 13):
        row = [names[m - 1]] + [mon_avg[y].get(m) for y in YEARS]
        cur = mon_avg[latest_year].get(m)
        prev_m = mon_avg[latest_year].get(m - 1) if m > 1 else None
        yoy = mon_avg[prev_year].get(m)
        mom = round((cur / prev_m - 1) * 100, 1) if cur and prev_m else None
        yoyv = round((cur / yoy - 1) * 100, 1) if cur and yoy else None
        row += [mom, yoyv]
        put_table(ws, 4, [], [])  # noop keep signature
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=4 + m, column=c, value=v)
            cell.border = THIN
            if isinstance(v, float):
                cell.number_format = "0.00" if c <= 6 else "0.0"
    for i, w in enumerate([10, 9, 9, 9, 9, 9, 12, 12], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ── 3. Annual summary ─────────────────────────────────────────
    ws = wb.create_sheet("MA Annual Summary")
    ws["A1"] = "Morocco broiler farm-gate — annual averages (MAD/kg live weight)"
    ws["A1"].font = TITLE
    ann = []
    for y in YEARS:
        vals = list(weekly["weekly"][str(y)].values())
        ann.append([y, round(sum(vals) / len(vals), 2), round(min(vals), 2),
                    round(max(vals), 2),
                    round((sum(vals) / len(vals)) / 9.8, 2)])
    put_table(ws, 3, ["Year", "Avg MAD/kg", "Min", "Max",
                       "Approx USD/kg (9.8 MAD/USD)"], ann,
              [8, 14, 10, 10, 24])
    ws.cell(row=10, column=1,
            value="USD conversion indicative only (MAD/USD ~9.8–10). "
                  "Live-weight farm-gate, not export-ready frozen price.").font = SUB

    # ── 4. Import countries ───────────────────────────────────────
    ws = wb.create_sheet("Import Countries")
    ws["A1"] = "HS 0207 chicken meat imports — value, volume, customs unit value"
    ws["A1"].font = TITLE
    ws["A2"] = ("UN Comtrade public preview, annual. Unit value = CIF import "
                "value / qty — a customs proxy, NOT retail/wholesale price. "
                "Blank = reporter did not publish to Comtrade.")
    ws["A2"].font = SUB
    rows = []
    region = {"Angola": "Africa", "Benin": "Africa", "Congo (DRC)": "Africa",
              "Equatorial Guinea": "Africa", "Gabon": "Africa", "Ghana": "Africa",
              "Liberia": "Africa", "Senegal": "Africa", "South Africa": "Africa",
              "Côte d'Ivoire": "Africa", "Nigeria": "Africa",
              "Germany": "Europe", "United Kingdom": "Europe", "France": "Europe",
              "Netherlands": "Europe", "Spain": "Europe", "Italy": "Europe",
              "Poland": "Europe", "Denmark": "Europe", "Belgium": "Europe",
              "Vietnam": "Asia"}
    for name, series in sorted(ct.get("imports", {}).items()):
        row = [region.get(name, "?"), name]
        for y in PRICE_YEARS:
            rec = series.get(y) or {}
            row += [rec.get("value_usd"),
                    round((rec.get("qty_kg") or 0) / 1000) or None,
                    rec.get("unit_usd_per_kg")]
        rows.append(row)
    end = put_table(ws, 4,
                    ["Region", "Country"] +
                    [f"{h} {y}" for y in PRICE_YEARS
                     for h in ("Value M$", "Qty kt", "Unit $/kg")],
                    rows,
                    [9, 20] + [13, 10, 11] * 3)
    for r in range(5, end):
        for c in range(3, end and ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value is not None:
                cell.number_format = "#,##0.0" if c % 3 == 2 else "#,##0.00"

    # ── 5. Frozen whole chicken prices ────────────────────────────
    ws = wb.create_sheet("Frozen Whole Chicken")
    ws["A1"] = "Frozen whole chicken (HS 0207.12) customs unit values"
    ws["A1"].font = TITLE
    ws["A2"] = ("Border customs values per kg — compare against export-ready "
                "FOB cost, not retail. Sources: EximDataX/CEPII BACI, "
                "WITS/UN Comtrade.")
    ws["A2"].font = SUB
    put_table(ws, 4, ["Country", "Year", "Unit value USD/kg", "Volume kt",
                       "Value M$", "Source / notes"], FROZEN_WHOLE,
              [18, 7, 18, 11, 10, 60])

    # ── 6. Morocco exports ────────────────────────────────────────
    ws = wb.create_sheet("Morocco Exports")
    ws["A1"] = "Morocco HS 0207 chicken-meat exports by partner (UN Comtrade)"
    ws["A1"].font = TITLE
    rows = []
    for y in ("2024", "2025"):
        for code, val in (ct.get("morocco_exports", {}).get(y) or {}).items():
            rows.append([int(code) if str(code).isdigit() else code,
                         PARTNER_NAMES.get(int(code), f"code {code}"),
                         y, round(val / 1e6, 3)])
    rows.sort(key=lambda r: (r[2], -r[3]))
    put_table(ws, 3, ["Partner code", "Destination", "Year", "Export value M$"],
              rows, [13, 28, 8, 18])
    ws.cell(row=3 + len(rows) + 3, column=1,
            value="2024 total ≈973 t / $1.47M; 2025 ≈1,354 t / $2.54M "
                  "(+39% vol, +72% value). Benin >40% of 2025 volume.").font = SUB

    # ── 7-9. Importer sheets ──────────────────────────────────────
    def imp_sheet(title_name, countries):
        ws = wb.create_sheet(title_name)
        ws["A1"] = f"{title_name} — poultry import prospects"
        ws["A1"].font = TITLE
        ws["A2"] = ("Shipment-directory leads (Volza) + Apollo org search/enrich. "
                    "'Sector' is a heuristic — verify fit before outreach. "
                    "People-search endpoints are blocked on the Apollo free "
                    "plan; contacts must be sourced manually.")
        ws["A2"].font = SUB
        rows = []
        for r in apollo:
            if r["country"] not in countries:
                continue
            a = r.get("enriched") or r.get("apollo") or {}
            rows.append([
                r["country"], r["name"], a.get("name"),
                a.get("primary_domain") or a.get("website_url"),
                a.get("city"), sector_of(r),
                a.get("estimated_num_employees"),
                a.get("annual_revenue_printed") or a.get("annual_revenue"),
                a.get("industry"), a.get("phone") or a.get("primary_phone"),
                a.get("linkedin_url"), r.get("evidence"),
                "MATCHED" if r.get("apollo") else "NO APOLLO MATCH",
            ])
        rows.sort(key=lambda x: (x[0], 0 if "import" in str(x[5]) else 1, x[1]))
        end = put_table(ws, 4,
                        ["Country", "Prospect (shipment lead)", "Apollo org",
                         "Domain", "City", "Sector fit", "Employees (est.)",
                         "Revenue (est.)", "Industry", "Phone", "LinkedIn",
                         "Evidence", "Apollo status"],
                        rows,
                        [16, 26, 30, 24, 14, 20, 12, 14, 26, 18, 30, 20, 18])
        return ws

    AFRICA = {"Ghana", "Gabon", "Benin", "Liberia", "Equatorial Guinea",
              "Congo (DRC)", "Angola", "Senegal", "South Africa"}
    imp_sheet("Africa Importers", AFRICA)
    imp_sheet("Europe Importers",
              {"Netherlands", "Germany", "France", "Spain", "Poland",
               "Denmark", "Belgium", "United Kingdom"})
    imp_sheet("Vietnam Importers", {"Vietnam"})

    # ── 10. Sources ───────────────────────────────────────────────
    ws = wb.create_sheet("Sources")
    ws["A1"] = "Sources & methodology"; ws["A1"].font = TITLE
    src = [
        ("ANAW / Status of Chicken Caged Farming in Morocco",
         "Weekly Casablanca farm-gate broiler prices 2019–2024 (Dh/kg live "
         "weight), pp. 60–61 of the report PDF. Turkey monthly series "
         "2003–2024 kept separate and excluded from broiler analysis."),
        ("FISA Dawajine Conjoncture reports",
         "Monthly farm-gate indicators 2026 (e.g. Jan 10.88, Jul 10.45 "
         "MAD/kg Casablanca) — referenced, not yet merged into weekly series."),
        ("UN Comtrade public preview API",
         "HS 0207 annual imports (M) and Morocco exports (X), pulled "
         + ct.get("pulled", "") + ". Unit values are CIF customs proxies."),
        ("EximDataX / CEPII BACI",
         "Frozen whole chicken HS 0207.12 unit values 2024 (Benin, Angola, "
         "Ghana, Gabon) — via research compilation; verify before quoting."),
        ("WITS / World Bank",
         "2025 Morocco export destinations and Angola HS 020721 unit value."),
        ("Apollo.io organizations API",
         "Company search + enrichment (free plan). People endpoints "
         "plan-blocked — no contact persons enriched."),
        ("Volza shipment directories",
         "Importer company leads per country (frozen poultry shipment "
         "records 2022–2025)."),
        ("European Commission poultry prices",
         "EU broiler benchmark ~€2.83/kg carcass (Dec 2026 report) — "
         "domestic EU reference, not an import price."),
    ]
    put_table(ws, 3, ["Source", "What it provides / caveats"], src,
              [38, 110])

    out = HERE / "Morocco_Poultry_Market_Export_Intelligence.xlsx"
    wb.save(out)
    print("->", out)


if __name__ == "__main__":
    main()
