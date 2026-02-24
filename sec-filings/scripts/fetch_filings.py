#!/usr/bin/env python3
"""
SEC EDGAR Filing Downloader
Downloads 10-K and 10-Q filings for a given company from SEC EDGAR.
Saves both HTML and PDF versions, organized by year.
"""

import argparse
import json
import os
import re
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

import requests

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
EDGAR_COMPANY_TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
EDGAR_SUBMISSIONS_URL = "https://data.sec.gov/submissions/CIK{cik}.json"
EDGAR_ARCHIVES_BASE = "https://www.sec.gov/Archives/edgar/data"
RATE_LIMIT_DELAY = 0.12  # ~8 requests/sec to stay under SEC's 10/sec limit


def build_headers(email: str) -> dict:
    """SEC EDGAR requires a User-Agent with company/contact info."""
    return {
        "User-Agent": f"SEC-Filing-Downloader/1.0 ({email})",
        "Accept-Encoding": "gzip, deflate",
    }


# ---------------------------------------------------------------------------
# CIK Resolution
# ---------------------------------------------------------------------------
def lookup_cik_by_ticker(ticker: str, headers: dict) -> tuple[str, str] | None:
    """Look up CIK and company name from a ticker symbol."""
    resp = requests.get(EDGAR_COMPANY_TICKERS_URL, headers=headers, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    ticker_upper = ticker.upper().strip()
    for entry in data.values():
        if entry.get("ticker", "").upper() == ticker_upper:
            cik = str(entry["cik_str"]).zfill(10)
            return cik, entry.get("title", ticker_upper)
    return None


def lookup_cik_by_name(name: str, headers: dict) -> tuple[str, str] | None:
    """Search for a company by name using the EDGAR full-text search."""
    # First try the company tickers file for an exact-ish match
    resp = requests.get(EDGAR_COMPANY_TICKERS_URL, headers=headers, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    name_lower = name.lower().strip()
    # Try exact match first
    for entry in data.values():
        if entry.get("title", "").lower() == name_lower:
            cik = str(entry["cik_str"]).zfill(10)
            return cik, entry["title"]
    # Try contains match
    matches = []
    for entry in data.values():
        if name_lower in entry.get("title", "").lower():
            matches.append(entry)
    if len(matches) == 1:
        cik = str(matches[0]["cik_str"]).zfill(10)
        return cik, matches[0]["title"]
    if len(matches) > 1:
        print(f"\nMultiple matches found for '{name}':")
        for m in matches[:10]:
            print(f"  - {m['title']} (ticker: {m.get('ticker', 'N/A')})")
        print("\nPlease specify a ticker symbol for an exact match.")
        return None
    return None


def resolve_company(company: str, headers: dict) -> tuple[str, str] | None:
    """Resolve a company identifier (ticker or name) to (CIK, company_name)."""
    # If it looks like a ticker (short, uppercase-ish, no spaces), try ticker first
    if len(company) <= 6 and " " not in company:
        result = lookup_cik_by_ticker(company, headers)
        if result:
            return result

    # Try name search
    result = lookup_cik_by_name(company, headers)
    if result:
        return result

    # If name search failed and we haven't tried ticker, try it now
    if len(company) > 6 or " " in company:
        result = lookup_cik_by_ticker(company, headers)
        if result:
            return result

    return None


# ---------------------------------------------------------------------------
# Filing Discovery
# ---------------------------------------------------------------------------
def get_filings(cik: str, filing_types: list[str], years: int, headers: dict) -> list[dict]:
    """Fetch the list of filings for a company from EDGAR submissions API."""
    url = EDGAR_SUBMISSIONS_URL.format(cik=cik)
    resp = requests.get(url, headers=headers, timeout=30)
    resp.raise_for_status()
    data = resp.json()

    cutoff_date = datetime.now() - timedelta(days=years * 365)

    # Collect filings from recent and older filing sets
    all_filings = []

    def process_filing_set(recent: dict):
        forms = recent.get("form", [])
        dates = recent.get("filingDate", [])
        accessions = recent.get("accessionNumber", [])
        primary_docs = recent.get("primaryDocument", [])

        for i in range(len(forms)):
            form = forms[i]
            # Match exact types and their amendments (e.g., 10-K/A)
            if not any(form == ft or form == f"{ft}/A" for ft in filing_types):
                continue

            filing_date = datetime.strptime(dates[i], "%Y-%m-%d")
            if filing_date < cutoff_date:
                continue

            accession = accessions[i].replace("-", "")
            all_filings.append({
                "form": form,
                "date": dates[i],
                "year": filing_date.year,
                "accession": accessions[i],
                "accession_nodash": accession,
                "primary_document": primary_docs[i],
                "cik": cik.lstrip("0"),
            })

    # Process recent filings
    if "filings" in data and "recent" in data["filings"]:
        process_filing_set(data["filings"]["recent"])

        # Process older filings if they exist
        for older_file in data["filings"].get("files", []):
            time.sleep(RATE_LIMIT_DELAY)
            older_url = f"https://data.sec.gov/submissions/{older_file['name']}"
            older_resp = requests.get(older_url, headers=headers, timeout=30)
            if older_resp.ok:
                process_filing_set(older_resp.json())

    # Sort by date descending
    all_filings.sort(key=lambda x: x["date"], reverse=True)
    return all_filings


# ---------------------------------------------------------------------------
# Filing Download
# ---------------------------------------------------------------------------
def download_filing_html(filing: dict, output_dir: Path, headers: dict) -> Path | None:
    """Download the primary HTML document for a filing."""
    url = (
        f"{EDGAR_ARCHIVES_BASE}/{filing['cik']}"
        f"/{filing['accession_nodash']}/{filing['primary_document']}"
    )

    time.sleep(RATE_LIMIT_DELAY)
    resp = requests.get(url, headers=headers, timeout=60)
    if not resp.ok:
        print(f"  WARNING: Failed to download {filing['form']} from {filing['date']} "
              f"(HTTP {resp.status_code})")
        return None

    # Create year directory
    year_dir = output_dir / str(filing["year"])
    year_dir.mkdir(parents=True, exist_ok=True)

    # Sanitize form type for filename (10-K/A -> 10-KA)
    form_safe = filing["form"].replace("/", "")
    filename = f"{form_safe}_{filing['date']}.html"
    filepath = year_dir / filename

    filepath.write_bytes(resp.content)
    return filepath


def convert_html_to_pdf(html_path: Path) -> Path | None:
    """Convert an HTML filing to PDF using weasyprint."""
    try:
        from weasyprint import HTML
        pdf_path = html_path.with_suffix(".pdf")
        HTML(filename=str(html_path)).write_pdf(str(pdf_path))
        return pdf_path
    except ImportError:
        return None
    except Exception as e:
        print(f"  WARNING: PDF conversion failed for {html_path.name}: {e}")
        return None


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(
        description="Download SEC 10-K and 10-Q filings from EDGAR"
    )
    parser.add_argument(
        "--company", required=True,
        help="Company ticker (e.g., AAPL) or name (e.g., 'Apple Inc.')"
    )
    parser.add_argument(
        "--output-dir", required=True,
        help="Directory to save filings"
    )
    parser.add_argument(
        "--years", type=int, default=5,
        help="Number of years of filings to fetch (default: 5)"
    )
    parser.add_argument(
        "--email", required=True,
        help="Contact email for SEC EDGAR User-Agent (required by SEC policy)"
    )
    parser.add_argument(
        "--filing-types", default="10-K,10-Q",
        help="Comma-separated filing types (default: '10-K,10-Q')"
    )
    parser.add_argument(
        "--skip-pdf", action="store_true",
        help="Skip PDF conversion (download HTML only)"
    )

    args = parser.parse_args()
    headers = build_headers(args.email)
    filing_types = [ft.strip() for ft in args.filing_types.split(",")]
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # --- Resolve company ---
    print(f"Looking up '{args.company}' on SEC EDGAR...")
    result = resolve_company(args.company, headers)
    if not result:
        print(f"ERROR: Could not find company '{args.company}' on EDGAR.")
        sys.exit(1)

    cik, company_name = result
    print(f"Found: {company_name} (CIK: {cik})")

    # --- Discover filings ---
    print(f"\nSearching for {', '.join(filing_types)} filings from the last {args.years} years...")
    time.sleep(RATE_LIMIT_DELAY)
    filings = get_filings(cik, filing_types, args.years, headers)

    if not filings:
        print("No filings found matching your criteria.")
        sys.exit(0)

    print(f"Found {len(filings)} filing(s):\n")
    for f in filings:
        print(f"  {f['form']:8s}  {f['date']}")

    # --- Check PDF capability ---
    can_pdf = not args.skip_pdf
    if can_pdf:
        try:
            import weasyprint  # noqa: F401
        except ImportError:
            print("\nNote: weasyprint not installed. Downloading HTML only.")
            print("Install with: pip install weasyprint --break-system-packages")
            can_pdf = False

    # --- Download ---
    print(f"\nDownloading to: {output_dir}/\n")
    success_count = 0
    fail_count = 0
    pdf_count = 0

    for filing in filings:
        label = f"{filing['form']} ({filing['date']})"
        print(f"  Downloading {label}...", end=" ", flush=True)

        html_path = download_filing_html(filing, output_dir, headers)
        if html_path:
            success_count += 1
            print(f"OK ({html_path.name})", end="")

            if can_pdf:
                print(" → converting to PDF...", end=" ", flush=True)
                pdf_path = convert_html_to_pdf(html_path)
                if pdf_path:
                    pdf_count += 1
                    print("OK")
                else:
                    print("FAILED")
            else:
                print()
        else:
            fail_count += 1

    # --- Summary ---
    print(f"\n{'='*50}")
    print(f"Download complete for {company_name}")
    print(f"  HTML files: {success_count}")
    if can_pdf:
        print(f"  PDF files:  {pdf_count}")
    if fail_count:
        print(f"  Failed:     {fail_count}")
    print(f"  Location:   {output_dir}/")
    print(f"{'='*50}")

    # Output a machine-readable summary as well
    summary = {
        "company": company_name,
        "cik": cik,
        "filings_found": len(filings),
        "html_downloaded": success_count,
        "pdf_converted": pdf_count if can_pdf else 0,
        "failed": fail_count,
        "output_dir": str(output_dir),
    }
    summary_path = output_dir / "download_summary.json"
    summary_path.write_text(json.dumps(summary, indent=2))


if __name__ == "__main__":
    main()
