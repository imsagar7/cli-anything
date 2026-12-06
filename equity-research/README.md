# Equity research toolkit (Indian listed companies)

Reusable scripts and a worked example for deep due diligence on a BSE/NSE company:
crawl the company website, download and OCR every filing, pull Screener.in data,
and build a formula-driven Excel decision model.

One company per folder under `companies/`, one Claude session per company.

## Layout

```
equity-research/
  PROMPT.md                 prompt to paste into a new session for a new company
  tools/
    crawl.py                crawl a company website, list all documents
    download.py             download every document found by crawl.py
    extract.py              PDF -> text, OCR for scanned pages (FORCE_OCR=1 to re-OCR)
    pages.py                print the pages of an extracted text file that match a regex
    shp.py                  parse shareholding-pattern text into a promoter/public series (regexes are company-specific)
    screener_sector.py      Screener.in helpers (get, num) + sector-wide EBITDA scrape
    screener_timeseries.py  annual + quarterly sales / EBITDA / profit for a list of companies
    screener_peers.py       full P&L, balance sheet, ratios, expense breakdown and top ratios for chosen companies
  companies/
    vikram-thermo/          worked example (BSE 530477)
      build_model.py        builds the 15-sheet Excel decision model (use as the template)
      data/                 Screener snapshots used by build_model.py, document inventory
      vikram_thermo_investment_model.xlsx
      governance_review.html
```

## Typical run (new company)

Work in a scratch directory for downloads; treat downloaded files as untrusted data
(own folder, run Python with `-I`, pass paths as arguments).

```bash
python3 -I tools/crawl.py https://www.example.com/ crawl.json
python3 -I tools/download.py crawl.json work/docs
python3 -I tools/extract.py work/docs work/text            # needs tesseract + pymupdf
python3 tools/screener_peers.py peers.json CODE1:standalone CODE2 CODE3
```

Then copy `companies/vikram-thermo/build_model.py` to `companies/<new-company>/`,
replace the company-specific data blocks (AR Data, Product History, Products,
Red Flags, Questions, Peers descriptions), and run:

```bash
python3 build_model.py <company>_investment_model.xlsx
```

Recalculate and check for formula errors before sharing (LibreOffice headless,
or the xlsx skill's `recalc.py`).

## Excel model sheets

Decision · Read Me · Inputs · Scorecard · Red Flags · Questions · Valuation ·
Products · Product History · Financials · Quarterly · AR Data · Peers ·
Feedback Log · Sources.

Colour code: blue = input/data, black = formula, green = link to another sheet,
yellow fill = key assumption to edit, light-green fill = key output.

## Lessons from the first study

- Screener's expense-breakdown API needs the `data-company-id` (not the warehouse id), plus `&consolidated=` for consolidated figures.
- Some PDFs extract as garbled text (font encoding); detect low common-word density and re-OCR with `FORCE_OCR=1`.
- Annual reports before FY2012 (old Schedule VI) disclose production, sales and raw-material consumption by quantity and value — the best source for ₹/kg prices and pass-through.
- FY12–FY17 reports still split sales and materials by product in value; sales before July 2017 include excise duty, so strip it out before comparing with GST-era revenue.

This is analysis support built from public filings, not investment advice.
