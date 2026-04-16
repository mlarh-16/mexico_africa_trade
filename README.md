# Mexico Trade Per State — Africa

A data pipeline that pulls Mexican state-level trade data from Data México and produces clean CSV and Excel outputs focused on trade with African countries.

Built in the context of **Mexico co-hosting the FIFA World Cup 2026**, this project uses trade data to highlight the ties between Mexican states and African nations.

Companion to [`Canada_trade_per_province_africa`](../Canada_trade_per_province_africa) (Canadian provinces × Africa) and [`fifa_us_africa_trade`](../fifa_us_africa_trade) (US states × Africa).

---

## Data Source

**Data México — OLAP cube `economy_foreign_trade_ent`**
Mexican foreign trade by state, country, product, and year. Operated by the Secretaría de Economía.

- Values are in US dollars (USD)
- Coverage: 2020 to latest published year (Data México publishes through the previous calendar year)
- API endpoint: `https://www.economia.gob.mx/datamexico/api/data.jsonrecords`
- [Vizbuilder UI](https://www.economia.gob.mx/datamexico/en/vizbuilder?booleans=8&cube=economy_foreign_trade_ent&cuts%5B0%5D=Country.Continent%2Caf&drilldowns%5B0%5D=Flow&drilldowns%5B1%5D=Country&drilldowns%5B2%5D=Geography.State&drilldowns%5B3%5D=Date+Year&drilldowns%5B4%5D=Product.Chapter&measures%5B0%5D=Trade+Value)

---

## Priority Countries

The following 10 African countries receive special focus in the outputs:

Algeria, Cape Verde, Democratic Republic of the Congo, Egypt, Ghana, Cote d'Ivoire, Morocco, Senegal, South Africa, Tunisia

Country names above match Data México's canonical spelling (e.g. "Cape Verde", not "Cabo Verde"; "Cote d'Ivoire" without accent).

---

## Outputs

Running the script produces a master long-format CSV in `raw_data/`, seven analysis CSVs in `output/`, and one combined Excel workbook:

| # | Sheet / CSV | Description |
|---|---|---|
| master | `raw_data/mexico_africa_trade_long.csv` | Full-grain long table: State × Year × Flow × Country × Category → trade value. All 7 outputs below derive from this. |
| 1 | `01_africa_total.csv` | State × Year × Flow → total trade with Africa |
| 2 | `02_all_countries.csv` | Breakdown by individual African country |
| 3 | `03_priority_countries.csv` | Same as #2, filtered to 10 priority countries |
| 4 | `04_all_by_category.csv` | All countries × product category (Data México `Chapter`) |
| 5 | `05_priority_by_category.csv` | Priority countries × product category |
| 6 | `06_partner_count_all.csv` | State × Year × Flow → number of distinct African countries traded with |
| 7 | `07_partner_count_priority.csv` | Same as #6, restricted to priority countries |
| bundle | `mexico_africa_trade.xlsx` | All 7 analysis CSVs as separate sheets |

**"Category" = Data México's 21-group `Chapter` taxonomy** (Animal Products, Foodstuffs, Mineral Products, Machines, etc.), not the international HS2 classification. The Data México cube also exposes an `HS2` level with ~96 chapters if finer granularity is needed later.

---

## Project Structure

```
Mexico_trade_per_state_africa/
├── context/                          # Project brief and agreed working spec
│   ├── Mexico_trade_context.docx     # Original brief from stakeholders
│   ├── Mexico_trade_context.md       # docx converted to markdown
│   └── project_context.md            # Agreed working spec
├── scripts/
│   ├── datamexico_scraper.py         # Main pipeline script
│   ├── config.py                     # Path configuration
│   ├── logger.py                     # Logging setup
│   └── __init__.py
├── raw_data/
│   └── mexico_africa_trade_long.csv  # Master long table (gitignored)
├── output/                           # Generated CSV + Excel outputs (gitignored)
├── pyproject.toml
├── .gitignore
├── LICENSE
└── README.md
```

---

## Setup and Usage

**Requirements:** Python ≥ 3.11, [uv](https://docs.astral.sh/uv/)

```bash
# Clone the repo and navigate into it
git clone <repo-url>
cd Mexico_trade_per_state_africa

# Run the pipeline (uv handles the environment automatically)
cd scripts
uv run python datamexico_scraper.py
```

The script will:
1. Fetch Africa trade data from the Data México OLAP cube (~10 MB, one API call)
2. Clean and filter to years ≥ 2020
3. Save the master long table to `raw_data/`
4. Write all 7 outputs + Excel bundle to `output/`

---

## License

MIT — see [LICENSE](LICENSE).
