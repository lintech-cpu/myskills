---
name: sec-filings
description: >
  Download SEC 10-K (annual) and 10-Q (quarterly) filings for any public company
  and save them to the user's computer. Accepts company tickers (AAPL, MSFT) or
  full company names (Apple Inc., Microsoft). Downloads both HTML and PDF versions,
  organized by year. Use this skill whenever the user mentions SEC filings, 10-K,
  10-Q, annual reports, quarterly reports, EDGAR, or wants to download/extract/fetch
  financial filings for a public company — even if they just say something like
  "get me Apple's financials" or "pull the latest reports for Tesla."
---

# SEC Filings Extractor

This skill downloads 10-K and 10-Q filings from SEC EDGAR for any US public company and saves them to the user's computer in both HTML and PDF format.

## How it works

The skill comes with a bundled Python script at `scripts/fetch_filings.py` that handles the entire workflow. Run it — don't rewrite it from scratch.

## Quick start

```bash
python /path/to/scripts/fetch_filings.py \
  --company "AAPL" \
  --output-dir "/path/to/output" \
  --years 5 \
  --email "user@example.com"
```

The `--company` flag accepts either a ticker symbol (like `AAPL`) or a company name (like `Apple Inc.`). The script tries ticker lookup first, then falls back to name search.

The `--email` flag is required by SEC EDGAR's fair-use policy — they ask that automated requests include a contact email in the User-Agent header. Use the user's email if they've provided one, or ask them for it.

## Step-by-step usage

1. **Ask for the company**: Get the company name or ticker from the user. If they've already said it, great — use that.

2. **Determine the output folder**: Save filings into the user's workspace folder. Create a subfolder named after the company, like `SEC-Filings/AAPL/`.

3. **Install dependencies** (first run only):
   ```bash
   pip install requests weasyprint --break-system-packages
   ```
   If `weasyprint` fails to install (it has system-level dependencies), fall back to HTML-only mode by adding `--skip-pdf` to the command.

4. **Run the script**:
   ```bash
   python <this-skill-dir>/scripts/fetch_filings.py \
     --company "<ticker-or-name>" \
     --output-dir "<workspace>/SEC-Filings/<TICKER>" \
     --years 5 \
     --email "<user-email>"
   ```

5. **Report results**: Tell the user what was downloaded, how many filings, and where they're saved. List any filings that failed to download.

## Output structure

```
SEC-Filings/AAPL/
├── 2021/
│   ├── 10-K_2021-10-29.html
│   ├── 10-K_2021-10-29.pdf
│   ├── 10-Q_2021-01-28.html
│   ├── 10-Q_2021-01-28.pdf
│   ├── 10-Q_2021-04-30.html
│   ├── 10-Q_2021-04-30.pdf
│   ├── 10-Q_2021-07-28.html
│   └── 10-Q_2021-07-28.pdf
├── 2022/
│   └── ...
└── ...
```

Files are named `<filing-type>_<filing-date>.<ext>` and organized into year folders based on the filing date.

## Configuration options

| Flag | Default | Description |
|------|---------|-------------|
| `--company` | (required) | Ticker symbol or company name |
| `--output-dir` | (required) | Where to save the filings |
| `--years` | 5 | How many years back to fetch |
| `--email` | (required) | Contact email for SEC User-Agent |
| `--filing-types` | `10-K,10-Q` | Comma-separated filing types |
| `--skip-pdf` | false | Skip PDF conversion (HTML only) |

## Edge cases and troubleshooting

- **Company not found**: The script will print suggestions if it can't find an exact match. Ask the user to clarify — maybe they misspelled the name or the company uses a different legal name in EDGAR.
- **Rate limiting**: SEC EDGAR allows 10 requests/second. The script includes built-in rate limiting, so this should be handled automatically.
- **Large filings**: Some 10-K filings are very large HTML documents (10+ MB). PDF conversion for these can take a while. Let the user know if it's slow.
- **PDF conversion fails**: If weasyprint isn't available, the script falls back to HTML-only mode and prints a warning. The HTML files are still fully usable — they can be opened in any browser.
- **Amended filings**: The script downloads 10-K/A and 10-Q/A (amended versions) as well, since they supersede the originals. These are labeled clearly in the filename.
