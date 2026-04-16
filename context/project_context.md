# FIFA Mexico Trade Project — Context

## Background

Mexico is co-hosting the FIFA World Cup in 2026. This project uses trade data to highlight the ties between Mexico and Africa, showing that African countries have ongoing trade relationships with Mexican states.

Parallel to `Canada_trade_per_province_africa` (Canada's provinces × Africa) and `fifa_us_africa_trade` (US states × Africa).

## Goal

Produce an Excel file showing trade between each Mexican state and African countries, from **2020 onward** (all years Data México has available from 2020).

## Data Source

Data México — Tesseract OLAP cube `economy_foreign_trade_ent`, operated by the Secretaría de Economía.

- **API base:** `https://www.economia.gob.mx/datamexico/api/data.jsonrecords`
- **Vizbuilder URL (source of the query pattern):** [link](https://www.economia.gob.mx/datamexico/en/vizbuilder?booleans=8&cube=economy_foreign_trade_ent&cuts%5B0%5D=Country.Continent%2Caf&drilldowns%5B0%5D=Flow&drilldowns%5B1%5D=Country&drilldowns%5B2%5D=Geography.State&drilldowns%5B3%5D=Date+Year&drilldowns%5B4%5D=Product.Chapter&measures%5B0%5D=Trade+Value)

### API query pattern

```
GET /datamexico/api/data.jsonrecords
  cube         = economy_foreign_trade_ent
  drilldowns   = Flow, Country, State, Date Year, Chapter
  measures     = Trade Value
  Continent    = af            (cut: filter to African countries)
  Date Year    = <year>        (optional cut: filter to a single year)
```

Use **level names only** in the `drilldowns` parameter (e.g. `State`, not `Geography.State`). The dotted notation in the UI URL is for the vizbuilder, not the API.

## Currency

Trade values are in **USD** (Data México default). Column labelled `Value (USD)`.

## Category Dimension

Output "category" = Data México's `Chapter` level (21 Datawheel product groups like *Animal Products*, *Foodstuffs*, *Machines*, *Mineral Products*, *Transportation*). This matches the `Product.Chapter` drilldown in the vizbuilder URL.

> Note: this is **not** the HS2 classification (which has ~96 chapters and lives in a separate `HS2` level of the cube). The docx originally said "HS2" but the URL used `Chapter`; we chose `Chapter` for readability and alignment with the vizbuilder.

## Priority Countries

| # | Country (project label) | Expected Data México label |
|---|-------------------------|---------------------------|
| 1 | Algeria | Algeria |
| 2 | Cape Verde | Cabo Verde |
| 3 | DR Congo | Congo, Dem. Rep. (to confirm during fetch) |
| 4 | Egypt | Egypt |
| 5 | Ghana | Ghana |
| 6 | Ivory Coast | Côte d'Ivoire (to confirm during fetch) |
| 7 | Morocco | Morocco |
| 8 | Senegal | Senegal |
| 9 | South Africa | South Africa |
| 10 | Tunisia | Tunisia |

Exact Data México spellings will be confirmed when the fetch script runs — a mapping table will live in the scripts.

## Master Dataset

After fetching, the full-grain long table is saved to `raw_data/mexico_africa_trade_long.csv` with columns:

`State, Year, Flow, African Country, Category, Value (USD)`

All 7 output CSVs below are derived from this master table.

## Outputs

### Output 1 — Continent Level
| State | Year | Flow | Value (USD) |
|----------|------|------|-------------|
| Jalisco | 2020 | Imports | $ |
| Jalisco | 2020 | Exports | $ |

### Output 2 — All African Countries
| State | Year | Flow | African Country | Value (USD) |
|----------|------|------|-----------------|-------------|
| Jalisco | 2020 | Imports | South Africa | $ |
| Jalisco | 2020 | Exports | Morocco | $ |

### Output 3 — Priority Countries Only
| State | Year | Flow | African Country | Value (USD) |
|----------|------|------|-----------------|-------------|
| Jalisco | 2020 | Imports | South Africa | $ |
| Jalisco | 2020 | Exports | Egypt | $ |

### Output 4 — All African Countries by Category
| State | Year | Flow | African Country | Category | Value (USD) |
|----------|------|------|-----------------|----------|-------------|
| Jalisco | 2020 | Imports | South Africa | Mineral Products | $ |
| Jalisco | 2020 | Exports | Morocco | Machines | $ |

### Output 5 — Priority Countries by Category
| State | Year | Flow | African Country | Category | Value (USD) |
|----------|------|------|-----------------|----------|-------------|
| Jalisco | 2020 | Imports | South Africa | Mineral Products | $ |
| Jalisco | 2020 | Exports | Egypt | Machines | $ |

### Output 6 — Partner Count, All African Countries (per flow)
| State | Year | Flow | African Partners Count |
|----------|------|------|------------------------|
| Jalisco | 2020 | Imports | 27 |
| Jalisco | 2020 | Exports | 34 |

### Output 7 — Partner Count, Priority Countries (per flow)
| State | Year | Flow | Priority Partners Count |
|----------|------|------|-------------------------|
| Jalisco | 2020 | Imports | 5 |
| Jalisco | 2020 | Exports | 7 |

### Final Bundle
`output/mexico_africa_trade.xlsx` — all 7 CSVs above as separate sheets.

## Project Structure

Mirrors `Canada_trade_per_province_africa/`:

```
Mexico_trade_per_state_africa/
├── README.md                 (project overview, run instructions)
├── LICENSE
├── pyproject.toml
├── context/
│   ├── Mexico_trade_context.docx    (original brief from user)
│   ├── Mexico_trade_context.md      (docx converted to markdown)
│   └── project_context.md           (this file — agreed working spec)
├── raw_data/
│   └── mexico_africa_trade_long.csv (master long table from API)
├── output/
│   ├── 01_africa_total.csv
│   ├── 02_all_countries.csv
│   ├── 03_priority_countries.csv
│   ├── 04_all_by_category.csv
│   ├── 05_priority_by_category.csv
│   ├── 06_partner_count_all.csv
│   ├── 07_partner_count_priority.csv
│   └── mexico_africa_trade.xlsx
└── scripts/
    ├── __init__.py
    ├── config.py
    ├── logger.py
    └── datamexico_scraper.py        (to be built)
```
