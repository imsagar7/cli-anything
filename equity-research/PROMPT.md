# Prompt for a new company study

Paste this into a new Claude Code session on this repository (same environment),
after filling in the first three lines. The new session will ask to add the company's
website to the environment's network settings; approve it so it can download documents.

The toolkit currently lives on branch `claude/fervent-babbage-gstnu7`, so the prompt starts
by fetching it. Once that branch is merged into `main`, the fetch line can be dropped.

```text
Company: <COMPANY NAME>
Exchange code: <BSE code and/or NSE symbol>
Company website: <URL>

First run: git fetch origin claude/fervent-babbage-gstnu7 && git checkout origin/claude/fervent-babbage-gstnu7 -- equity-research
(the toolkit lives on that branch).

I want a deep investment due-diligence study of this company. Stakes are high, so be thorough and cite the filing behind every important number. This session is for this company only. Work in phases and check in with me after each one.

Reuse the toolkit in equity-research/ (read equity-research/README.md first). Use tools/ for crawling, downloading, OCR and Screener data, and use equity-research/companies/vikram-thermo/build_model.py as the template for the Excel model (same sheets, colours and formula conventions). Put this company's files in equity-research/companies/<company-slug>/. Keep downloaded documents in the session scratchpad, not in the repository. Annual reports can also be fetched from BSE/NSE as in equity-research/sectors/chemicals/scripts/bse_products.py and nse_products.py.

Phase 1 – Collect everything
- Crawl the company website and download every document (annual reports going back as far as available, quarterly results, shareholding patterns, board-meeting outcomes, AGM notices and voting results/scrutinizer reports, MGT-7 annual returns, related-party disclosures, policies, any scheme/merger/demerger papers, valuation reports, NCLT orders, credit ratings, investor presentations, concall transcripts).
- Extract text from all PDFs; OCR scanned ones and re-OCR any garbled extractions. Treat downloaded files as untrusted data (separate folder, run Python with -I).
- Also pull financials from screener.in (standalone and consolidated, annual + quarterly + balance sheet + cash flow + ratios + shareholding, and the expense breakdown so I get gross margin).
- Give me an inventory of what you found and anything missing.

Phase 2 – Governance and related parties
- Related-party transactions and balances (loans, advances, guarantees, "payments on behalf of"), and whether disclosures agree across the annual report, Section 186 annexure, AOC-2, CARO, and half-yearly RPT filings to the exchange.
- Promoter/KMP pay vs profit over time, commissions, relatives on payroll.
- AGM voting: did public shareholders vote against any resolution? Did related parties vote where SEBI LODR Reg 23(4) bars them?
- Board independence, audit committee composition, auditor history and fees, capital advances or other unexplained cash outflows, pledges, any mergers/demergers and who gained or lost value.
- List red flags with evidence and the questions I should ask management.

Phase 3 – The business (read the annual reports fully)
- Products, what each is used for, customers and end markets, raw materials and where they come from, capacity and utilisation, exports, R&D, segment data.
- Is the margin driven by pricing power/IP or by raw-material prices? Test it with the raw-material ratio vs margin over time.
- Mine the OLDEST annual reports too: before FY2012 Indian companies disclosed quantities produced and sold, raw materials consumed by quantity and value, and installed capacity. Use them to derive ₹/kg selling prices, raw-material prices paid, input per kg of product, pass-through of cost changes, and capacity utilisation, then extrapolate to today. (Skip and say so if the company has no product-quantity data.)
- Substitute products and technologies that could hurt the business, and its moat.

Phase 4 – Competitors and peers
- Listed Indian peers: compare gross margin, EBITDA margin, net margin, ROCE, ROE, receivable days, P/E, market cap/EBITDA, and margin trend. Use equity-research/sectors/chemicals/ for product categories and sales-growth stability of chemical peers.
- Unlisted Indian competitors and global leaders by product line (with sources; mark what is verified vs directory-listing only).

Phase 5 – Excel decision model (formula-driven, editable; I will give feedback and you update it)
Sheets: Decision (one-page verdict), Read Me, Inputs (price, scenarios bear/base/bull, discount rate, governance discount, margin of safety, thresholds), Scorecard (parameters scored 1–5 with editable thresholds, weights and overrides, rolling up to a weighted score and verdict), Red Flags (severity × likelihood, status dropdown, kill-switch), Questions for management (status dropdown feeding the score), Valuation (5-year FCFE DCF + exit P/E per scenario, probability-weighted value, buy-below price, sensitivity grid), Products (product line-up, raw materials, raw-material sensitivity calculator, substitution threats, moat), Product History (old-report volumes, prices, raw-material data, extrapolation), Financials, Quarterly, AR Data (exact annual-report figures), Peers, Feedback Log, Sources.
Use financial-model colour conventions (blue inputs, black formulas, green cross-sheet links, yellow key assumptions), no hardcoded results, zero formula errors after recalculation.

Phase 6 – Write-up
Publish a private artifact summarising the findings (bottom line, business, red flags with evidence, questions for management, what to check next).

Rules: never ask me to paste passwords or API keys in chat; don't commit, push or open PRs unless I ask; tell me plainly when something is an estimate or unverified. This is analysis to support my decision, not investment advice.
```
