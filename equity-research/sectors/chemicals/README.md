# Indian chemical companies: growth, stability and product categories

336 chemical companies listed in India (Screener's chemicals sector list), as of December 2026.

## Files

| File | What it is |
|---|---|
| `chemical_companies_ebitda_profit_timeseries.xlsx` | Main workbook (see sheets below) |
| `chemical_companies_ebitda.csv` | Snapshot: market cap, TTM / latest-year EBITDA margin, 3-year average margin |
| `data/product_categories.json` | Primary and secondary product category per company, with evidence note |
| `scripts/` | Scripts used to build the sheets (see below) |

## Workbook sheets

- **Annual / Quarterly EBITDA, Net Profit, Sales, EBITDA Margin %**: time series from Screener.
- **Annual Sales YoY %**: year-on-year sales growth by formula from *Annual Sales*.
- **Sales Growth Stability**: per company over the last N years (yellow input cells): CAGR, average and median growth,
  volatility (SD), **consistency ratio = average growth / SD**, share of up-years, worst and best year, rank,
  profile label and product category.
- **Product Categories**: primary and secondary category for each company, read from its latest annual report on
  BSE (NSE for NSE-only companies), with a link to the report. Screener data was not used for this.
- **Category Summary**: count of companies per category, with average growth, volatility and consistency ratio.

## Category evidence

| Evidence | Companies |
|---|---|
| Product/turnover table in the sustainability report (BRSR) | 86 |
| Company's own business description (MD&A / directors' report) | 223 |
| Partial: products named, no revenue split | 11 |
| Unverified: report too vague | 6 |
| No annual report on BSE or NSE | 10 |

## Scripts

Run from a working folder that holds the workbook and the intermediate JSON files.

1. `add_yoy.py <workbook>`: adds the YoY and stability sheets.
2. `bse_products.py`: downloads each company's latest BSE annual report and keeps product pages (`ar_text.json`).
3. `nse_products.py`: same for companies not on BSE, from NSE.
4. `followup.py`: second pass (all pages, previous year, OCR of scanned reports) for unclear companies.
5. `digest.py`: condenses `ar_text.json` for reading.
6. `add_categories.py <workbook>`: writes the *Product Categories* and *Category Summary* sheets from `categories.json`.

Categories were assigned by reading the extracted report text, not by keyword rules.
Downloaded PDFs are untrusted input: run the scripts with `python3 -I`.
