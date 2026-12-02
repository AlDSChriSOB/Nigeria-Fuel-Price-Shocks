# NG12 · Nigeria fuel shock tracker

For a transport or consumer-price analyst, this project compares petrol retail prices, bus fares and food prices around observed monthly price changes. It is a short retrospective national case study, not a causal estimate of fuel pass-through.

**March 2026** had the largest petrol increase among the eight calculated monthly changes: petrol +22.55%, urban bus +14.86%, intercity bus +17.95%, and food CPI +4.17%. Across the same eight changes, Pearson r with petrol was +0.39 for urban bus, +0.64 for intercity bus and +0.54 for food CPI. A coincident shock can dominate such a short series. No confidence interval, causality claim or forecast is warranted.

## Run and inspect
- Open `index.html` offline. `observations.csv` is suitable for Power BI, Excel or Tableau; `report.json` records workbook names, SHA-256 digests, source identifiers by month and descriptive metrics.
- Rebuild with Python 3.10+: `python -m pip install -r requirements.txt`, `python run.py`, `python -m unittest -v`. Optional `--cache` accepts unmodified official ZIPs named by catalogue and archive ID.
- The pipeline ingests 16 official ZIPs, validates their schemas, reads the agency-reported national averages, reconciles repeated monthly values and joins on a fixed monthly key. It fails instead of filling an unmatched month. Petrol is NGN/litre; bus is NGN/trip; food is the rebased CPI index (2024=100). Data differ from household-specific budgets or informal quoted fares.

Primary sources: NBS [Petrol Price Watch](https://microdata.nigerianstat.gov.ng/index.php/catalog/157/related-materials), [Transport Fare Watch](https://microdata.nigerianstat.gov.ng/index.php/catalog/161/related-materials) and [CPI release catalogue](https://microdata.nigerianstat.gov.ng/index.php/catalog/154/related-materials).
