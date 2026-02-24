---
name: dataroom-extractor
description: >
  Extract structured financial data from a folder of SEC filings (10-K, 10-Q HTML files).
  Pulls the three financial statements (Income Statement, Balance Sheet, Cash Flow Statement)
  plus segment data, key metrics, MD&A highlights, risk factors, and other useful qualitative
  and quantitative information. Outputs a structured JSON file that other skills (like
  financial-spread) can consume. Use this skill whenever the user wants to "extract data from
  filings", "read through a dataroom", "parse SEC filings", "pull financials from 10-Ks",
  "analyze a company's filings folder", or anything involving reading SEC filing HTML files
  and extracting structured data from them. Also trigger if the user has a folder of downloaded
  SEC filings and wants to do anything analytical with them — even if they don't say "extract."
---

# Dataroom Extractor

This skill reads SEC filing HTML files (10-K and 10-Q) from a folder and extracts structured financial data into a clean JSON file. It's designed to be the first step in a pipeline — the JSON output can feed into the `financial-spread` skill for Excel output, or be used directly for analysis.

## How it works

The skill bundles a Python script at `scripts/extract_filings.py` that handles the heavy lifting: parsing HTML, identifying financial statement tables, and extracting the numbers. Run it — don't rewrite it.

The script works in two passes:

1. **Table extraction** (automated): Parses each HTML filing, finds tables that look like financial statements using keyword matching, and extracts the raw row/column data into a structured format.

2. **Intelligent assembly** (your job): After the script runs, you review the extracted tables, identify which are the consolidated IS/BS/CF (not segment breakdowns), and assemble the final clean JSON. The script does most of the work, but SEC filings vary across companies, so you may need to use judgment to pick the right tables.

## Quick start

```bash
python <this-skill-dir>/scripts/extract_filings.py \
  --input-dir "/path/to/company/filings" \
  --output-file "/path/to/output/extracted_data.json"
```

## Step-by-step usage

1. **Identify the filings folder**: The user should have a folder with SEC filing HTML files (typically created by the `sec-filings` skill). The folder is organized by year, with files like `10-K_2025-11-19.html`.

2. **Run the extraction script**:
   ```bash
   python <this-skill-dir>/scripts/extract_filings.py \
     --input-dir "<path-to-filings-folder>" \
     --output-file "<path-to-filings-folder>/extracted_data.json"
   ```
   The script scans all `.html` files recursively, identifies financial statement tables, and outputs structured JSON.

3. **Review the output**: Read the JSON file. The script extracts tables and classifies them as `income_statement`, `balance_sheet`, `cash_flow`, or `other`. Check that:
   - The consolidated statements were found (not just segment breakdowns)
   - The numbers look reasonable (spot-check a few values against the source)
   - The date periods are correct

4. **Enrich with qualitative data** (if the user wants "everything useful"): After the automated extraction, read through the filing HTML to pull out:
   - MD&A highlights (management's discussion — look for the section header)
   - Key risk factors
   - Guidance or forward-looking statements
   - Segment breakdown details
   - Notable accounting policy changes

   Add these to the JSON under a `qualitative` key. This step requires your judgment — the script only handles the quantitative tables.

5. **Save and report**: Tell the user what was extracted — how many filings processed, how many periods of data, and any issues encountered.

## Output format

The script produces JSON structured like this:

```json
{
  "company": "D.R. HORTON, INC.",
  "extraction_date": "2026-02-23",
  "filings_processed": 20,
  "financial_data": {
    "annual": {
      "2025": {
        "filing_type": "10-K",
        "filing_date": "2025-11-19",
        "period_end": "September 30, 2025",
        "income_statement": {
          "revenues": 34250.4,
          "cost_of_sales": 26134.2,
          ...
        },
        "balance_sheet": { ... },
        "cash_flow_statement": { ... }
      }
    },
    "quarterly": {
      "2026-Q1": {
        "filing_type": "10-Q",
        "filing_date": "2026-01-22",
        "period": "Three Months Ended December 31, 2025",
        ...
      }
    }
  },
  "qualitative": {
    "risk_factors": [...],
    "mda_highlights": [...],
    "segment_data": { ... }
  }
}
```

Line items use snake_case keys derived from the filing's own labels (e.g., `selling_general_and_administrative_expense`). Values are in the units stated in the filing (typically millions).

## Important notes

- **10-K filings typically contain 2-3 years** of IS and CF data, and 2 years of BS data. The script extracts all periods present, so you'll often get overlapping data across filings. Prefer the most recent filing's numbers for each period (they may contain restatements).
- **10-Q filings contain quarterly data** (current quarter vs. same quarter prior year). These go into the `quarterly` section.
- **Units**: The script preserves the filing's units. Most large-cap filings report in millions. Check the header row of each table — it usually says "(In millions)" or "(In thousands)".
- **Negative numbers**: SEC filings use parentheses for negatives, e.g., `( 315.7 )`. The script converts these to negative floats.
- **Amended filings** (10-K/A, 10-Q/A): These supersede the original. If both exist for the same period, prefer the amended version.
