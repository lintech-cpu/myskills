---
name: financial-spread
description: >
  Create an investment banking-style historical financial spread in Excel (.xlsx)
  from extracted SEC filing data. Builds a professional three-statement model with
  Income Statement, Balance Sheet, and Cash Flow Statement tabs, plus a Summary tab
  with key metrics. Uses IB formatting conventions: blue for hardcodes, black for formulas,
  proper number formatting, and clean layout. Use this skill whenever the user wants to
  "spread financials", "build a financial model", "create a three-statement spread",
  "make an Excel model from filings", "spread the 10-Ks", or anything involving turning
  SEC filing data into a structured Excel financial model. Also trigger when the user
  has extracted financial data (JSON from the dataroom-extractor skill) and wants it
  in Excel format — even if they just say "put this in a spreadsheet" or "I need this
  in Excel." This skill pairs naturally with the dataroom-extractor skill.
---

# Financial Spread Builder

This skill takes structured financial data (typically the JSON output from the `dataroom-extractor` skill) and builds a professional, IB-style historical financial spread in Excel.

## How it works

The skill bundles a Python script at `scripts/build_spread.py` that creates the Excel workbook. It uses `openpyxl` for fine-grained formatting control to match investment banking standards.

## Quick start

```bash
python <this-skill-dir>/scripts/build_spread.py \
  --input-file "/path/to/extracted_data.json" \
  --output-file "/path/to/output/Financial_Spread.xlsx" \
  --company-name "D.R. Horton"
```

## Step-by-step usage

1. **Get the extracted data**: The input should be a JSON file produced by the `dataroom-extractor` skill. If the user hasn't run extraction yet, run it first using that skill.

2. **Determine scope**: Ask the user (or infer from context) what they want:
   - Annual only? Annual + quarterly? Just the last 3 years?
   - The `--years` flag controls how many years of annual data to include.
   - Add `--include-quarterly` to add quarterly columns for the most recent periods.

3. **Run the script**:
   ```bash
   python <this-skill-dir>/scripts/build_spread.py \
     --input-file "<path-to-extracted-json>" \
     --output-file "<workspace>/Financial_Spread.xlsx" \
     --company-name "<Company Name>" \
     --years 5
   ```

4. **Recalculate formulas** (if the xlsx skill's recalc script is available):
   ```bash
   python /sessions/practical-quirky-davinci/mnt/.skills/skills/xlsx/scripts/recalc.py "<output-file>"
   ```

5. **Review and report**: Open the file to verify it looks right. Tell the user what's in it and where it's saved.

## Output structure

The workbook contains these tabs:

### Income Statement
- Revenue and revenue breakdown
- Cost of sales
- Gross profit (formula)
- SG&A and other operating expenses
- Operating income (formula)
- Other income/expense
- Pre-tax income (formula)
- Income tax expense
- Net income (formula)
- EPS (basic and diluted)
- Shares outstanding

### Balance Sheet
- Current assets (cash, receivables, inventory)
- Non-current assets (PP&E, goodwill, other)
- Total assets (formula)
- Current liabilities (AP, accrued expenses)
- Non-current liabilities (long-term debt)
- Total liabilities (formula)
- Stockholders' equity components
- Total equity (formula)
- Total liabilities + equity (formula, should tie to total assets)

### Cash Flow Statement
- Operating activities (net income + adjustments + working capital changes)
- Net cash from operations (formula)
- Investing activities (capex, acquisitions, other)
- Net cash from investing (formula)
- Financing activities (debt, dividends, buybacks)
- Net cash from financing (formula)
- Net change in cash (formula)
- Beginning cash balance
- Ending cash balance (formula)

### Summary
- Key income metrics: Revenue, Gross Profit, EBITDA, Net Income
- Key margins: Gross Margin, EBITDA Margin, Net Margin
- Key balance sheet items: Total Assets, Total Debt, Cash, Equity
- Key ratios: Debt/Equity, ROE, ROA
- Key cash flow: CFO, Capex, FCF

## Formatting standards

The script follows IB conventions:
- **Blue text** (RGB 0,0,255) for all hardcoded data values
- **Black text** for all formulas and calculations
- **Borders**: Thin bottom border on header rows, double-line bottom border on totals
- **Number format**: `#,##0.0` for financials (in millions), `0.0%` for percentages, `$#,##0.00` for per-share data
- **Negative numbers**: Shown in parentheses
- **Column A**: Line item labels, left-aligned
- **Data columns**: Right-aligned, one column per period
- **Header row**: Company name, fiscal year, period end date
- **Units row**: "($ in millions, except per share data)"

## Configuration options

### Annual spread (`build_spread.py`)
| Flag | Default | Description |
|------|---------|-------------|
| `--input-file` | (required) | Path to extracted JSON data |
| `--output-file` | (required) | Where to save the .xlsx |
| `--company-name` | (auto) | Company name for headers |
| `--years` | 5 | Number of annual periods to include |

### Quarterly spread (`build_quarterly_spread.py`)
| Flag | Default | Description |
|------|---------|-------------|
| `--input-file` | (required) | Path to extracted JSON data |
| `--output-file` | (required) | Where to save the .xlsx |
| `--company-name` | (auto) | Company name for headers |
| `--start-fy` | (none) | First fiscal year to include (e.g. `2021`). Combine with `--end-fy` for an exact range. |
| `--end-fy` | (none) | Last fiscal year to include (e.g. `2025`). Combine with `--start-fy`. |
| `--years` | all | Fallback: number of most-recent fiscal years when no range is given |

The quarterly script automatically recovers prior-year quarter data from the comparison columns embedded in each 10-Q filing, so it can produce one fiscal year further back than the oldest direct filing without any extra downloads. Q4 values are always backed into from the annual 10-K minus Q1+Q2+Q3 (shown in italics in the output).

## Notes

- The script maps extracted line items to standardized IB categories. Because line item labels vary across companies, the mapping uses fuzzy matching — it should work for most US public companies, but you may need to adjust if a company uses unusual terminology.
- Calculated fields (gross profit, operating income, totals) use Excel formulas, not hardcoded values, so the spreadsheet remains dynamic.
- Source data values are hardcoded in blue per IB convention — they come from the filings and aren't calculated.
