# risks_for_food_companies
What are food companies afraid of? A text-analysis study of risk disclosures (Item 1A, Form 10-K) of 8 U.S. food &amp; beverage companies, FY2021–FY2025, using SEC EDGAR data and a dictionary-based risk classifier.

What Are Food Companies Afraid Of?
This repository contains the data, code and analysis for a study of how major U.S. food and beverage companies describe their business risks. We analyze the Risk Factors section (Item 1A) of Form 10-K annual reports filed with the SEC for 8 companies over FY2021–FY2025 (40 company-year observations).
Companies: Coca-Cola (KO), Conagra Brands (CAG), General Mills (GIS), Campbell’s (CPB), Mondelez (MDLZ), Hershey (HSY), Kraft Heinz (KHC), Tyson Foods (TSN).
Pipeline:
Filing registry. Collect 10-K filings from SEC EDGAR (CIK, fiscal year end, filing date, auditor) and cross-check them against the SEC API.
Extraction. Pull the full Item 1A text from each filing and check it for truncation.
Classification. Tag risk categories with a keyword dictionary (risk_dictionary.py). Every match keeps its supporting text evidence.
Validation. Compare automatic results with manual annotation (precision / recall), then refine and freeze the dictionary.
Analysis. Find industry-wide vs. company-specific risks, track year-over-year trends, spot emerging and disappearing risks, and link them to external events (inflation, supply chains, tariffs, geopolitics). Also look at Item 1A length and auditors (Big Four or not).
Outputs: a company × risk category heatmap, risk trend charts, an auditor table, and a final analytical report.
All results are reproducible from the final CSV and the versioned dictionary.

## How to reproduce

```bash
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
```

| Step | Command | Output |
|---|---|---|
| 1. Filing register (SEC API reconciliation) | `.venv/bin/python ba1_pipeline.py stage1 --email you@domain` | `out/state_stage1.json` |
| 2. Item 1A extraction | `.venv/bin/python ba1_pipeline.py extract --email you@domain` | `out/item1a/`, `out/Table1_reconciled.xlsx`, `out/review_sample.csv` |
| 3. Risk classification | `.venv/bin/python classify.py` | `out/stage3/` (Table 2 and per-observation metrics) |
| 5. Item 1A length and auditors (BA-1) | `.venv/bin/python ba1_stage5.py` | `stage5_ba1/` |
| 5. Risk tables and charts (BA-2) | `.venv/bin/python ba2_stage5.py --input out/stage3` | `stage5_ba2/` |

SEC responses are cached in `out/cache/` (not in git), so re-running step 2 needs no network once the cache exists; on a fresh clone the `--email` is required by SEC for the User-Agent header.

Word counts (`Words` in the register, `Word Count` in `observations.csv`) are computed by the same function (`classify.normalize` + `count_words`), so they match the denominator of mentions per 1000 words. Item 1A length changes over 15% year-on-year are flagged in the register and added to the EPE review sample.

Stage 4 (manual check and dictionary calibration) is in `stage4/` and `stage4_EPE/`. Until the dictionary is frozen, Stage 5 numbers are computed with `DICTIONARY_VERSION = "v0.1-draft"` and are preliminary.
