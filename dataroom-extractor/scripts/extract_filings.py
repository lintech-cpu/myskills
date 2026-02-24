#!/usr/bin/env python3
"""
SEC Filing Financial Data Extractor
Parses HTML SEC filings (10-K, 10-Q) and extracts structured financial data.
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path

from bs4 import BeautifulSoup


# ---------------------------------------------------------------------------
# Table classification keywords
# ---------------------------------------------------------------------------
IS_KEYWORDS = [
    "revenue", "net income", "cost of sales", "cost of", "gross profit",
    "operating income", "earnings per share", "selling, general",
    "income before income tax", "income tax expense"
]
BS_KEYWORDS = [
    "total assets", "total liabilities", "stockholders", "equity",
    "cash and cash equivalents", "accounts payable", "retained earnings",
    "total equity"
]
CF_KEYWORDS = [
    "operating activities", "investing activities", "financing activities",
    "depreciation", "net cash provided", "net cash used",
    "cash, cash equivalents"
]


def classify_table(text: str) -> tuple[str, int]:
    """Classify a table as IS, BS, CF, or other based on keyword matching."""
    text_lower = text.lower()
    is_score = sum(1 for kw in IS_KEYWORDS if kw in text_lower)
    bs_score = sum(1 for kw in BS_KEYWORDS if kw in text_lower)
    cf_score = sum(1 for kw in CF_KEYWORDS if kw in text_lower)

    scores = {"income_statement": is_score, "balance_sheet": bs_score, "cash_flow": cf_score}
    best = max(scores, key=scores.get)
    best_score = scores[best]

    if best_score < 3:
        return "other", best_score
    return best, best_score


def parse_number(text: str) -> float | str | None:
    """Parse a number from SEC filing format, handling parentheses for negatives."""
    text = text.strip()
    if not text or text in ("$", "—", "—", "-"):
        if text in ("—", "—", "-"):
            return 0.0
        return None

    # Remove $ signs and spaces
    text = text.replace("$", "").replace(",", "").strip()
    if not text:
        return None

    # Handle parentheses = negative
    is_negative = False
    if "(" in text and ")" in text:
        is_negative = True
        text = text.replace("(", "").replace(")", "").strip()

    # Handle percentage
    if "%" in text:
        text = text.replace("%", "").strip()
        try:
            val = float(text)
            return -val if is_negative else val
        except ValueError:
            return None

    try:
        val = float(text)
        return -val if is_negative else val
    except ValueError:
        return None


def extract_table_data(table) -> dict:
    """Extract structured data from an HTML table element."""
    rows = table.find_all("tr")
    if not rows:
        return {}

    result = {
        "header_text": "",
        "periods": [],
        "line_items": []
    }

    # Extract all row data
    raw_rows = []
    for row in rows:
        cells = row.find_all(["td", "th"])
        cell_texts = [c.get_text(" ", strip=True) for c in cells]
        raw_rows.append(cell_texts)

    # Identify header rows (first few rows usually contain period info)
    header_rows = []
    data_rows = []
    for i, row_cells in enumerate(raw_rows):
        non_empty = [c for c in row_cells if c.strip()]
        text = " ".join(non_empty).lower()

        # Header indicators
        if any(h in text for h in ["ended", "september", "december", "march", "june",
                                     "in millions", "in thousands", "unaudited"]):
            header_rows.append(non_empty)
        elif i < 3 and len(non_empty) <= 5:
            header_rows.append(non_empty)
        else:
            data_rows.append(non_empty)

    result["header_text"] = " | ".join([" ".join(r) for r in header_rows])

    # Extract periods from headers
    period_pattern = re.compile(r'20\d{2}')
    for row in header_rows:
        for cell in row:
            years = period_pattern.findall(cell)
            for y in years:
                if y not in result["periods"]:
                    result["periods"].append(y)

    # Extract line items
    for row_cells in data_rows:
        non_empty = [c for c in row_cells if c.strip()]
        if not non_empty:
            continue

        # First non-empty cell that's not just a number is the label
        label = None
        values = []
        for cell in non_empty:
            parsed = parse_number(cell)
            if parsed is not None and label is not None:
                values.append(parsed)
            elif label is None and not cell.strip().replace("$", "").replace(",", "").replace(".", "").replace("(", "").replace(")", "").replace("-", "").replace(" ", "").isdigit():
                # Check if this is a text label (not purely numeric)
                maybe_num = parse_number(cell)
                if maybe_num is None or (isinstance(cell, str) and len(cell) > 3 and not cell.replace("$", "").replace(",", "").replace(".", "").replace(" ", "").replace("(", "").replace(")", "").replace("-", "").isdigit()):
                    label = cell.strip()
                else:
                    if label is None:
                        label = ""
                    values.append(maybe_num)
            else:
                if label is None:
                    label = cell.strip()
                else:
                    parsed = parse_number(cell)
                    if parsed is not None:
                        values.append(parsed)

        if label and values:
            # Create a clean key from the label
            key = re.sub(r'[^a-z0-9\s]', '', label.lower()).strip()
            key = re.sub(r'\s+', '_', key)
            if key:
                # Handle duplicate keys (e.g., "Basic" appearing for both EPS and shares)
                # by appending a counter suffix
                existing_keys = [item["key"] for item in result["line_items"]]
                if key in existing_keys:
                    counter = 2
                    while f"{key}_{counter}" in existing_keys:
                        counter += 1
                    key = f"{key}_{counter}"
                result["line_items"].append({
                    "label": label,
                    "key": key,
                    "values": values
                })

    return result


def process_filing(filepath: Path) -> dict:
    """Process a single SEC filing HTML file and extract financial tables."""
    with open(filepath, "r", errors="ignore") as f:
        html = f.read()

    soup = BeautifulSoup(html, "html.parser")
    tables = soup.find_all("table")

    # Parse filename for metadata
    filename = filepath.stem  # e.g., "10-K_2025-11-19"
    parts = filename.split("_")
    filing_type = parts[0] if parts else "unknown"
    filing_date = parts[1] if len(parts) > 1 else "unknown"

    filing_data = {
        "filepath": str(filepath),
        "filing_type": filing_type,
        "filing_date": filing_date,
        "tables": []
    }

    for i, table in enumerate(tables):
        text = table.get_text(" ", strip=True)
        if len(text) < 100:
            continue

        classification, score = classify_table(text)
        if classification == "other" and score < 2:
            continue

        table_data = extract_table_data(table)
        if not table_data.get("line_items"):
            continue

        table_data["table_index"] = i
        table_data["classification"] = classification
        table_data["confidence_score"] = score
        filing_data["tables"].append(table_data)

    return filing_data


def identify_consolidated_statements(filing_data: dict) -> dict:
    """
    From all extracted tables, identify the most likely consolidated
    IS, BS, and CF statements (not segment breakdowns).
    """
    statements = {
        "income_statement": None,
        "balance_sheet": None,
        "cash_flow": None,
    }

    for stmt_type in statements:
        candidates = [t for t in filing_data["tables"] if t["classification"] == stmt_type]
        if not candidates:
            continue

        # Prefer tables with more line items and higher confidence
        # Segment tables typically have columns for each segment, while
        # consolidated tables have year columns
        best = max(candidates, key=lambda t: (t["confidence_score"], len(t["line_items"])))
        statements[stmt_type] = best

    return statements


def build_structured_output(all_filings: list[dict]) -> dict:
    """Build the final structured JSON from all processed filings."""
    output = {
        "extraction_date": datetime.now().strftime("%Y-%m-%d"),
        "filings_processed": len(all_filings),
        "filings": []
    }

    for filing in all_filings:
        statements = identify_consolidated_statements(filing)

        filing_entry = {
            "filing_type": filing["filing_type"],
            "filing_date": filing["filing_date"],
            "source_file": filing["filepath"],
        }

        for stmt_name, table_data in statements.items():
            if table_data is None:
                filing_entry[stmt_name] = None
                continue

            stmt = {
                "header": table_data.get("header_text", ""),
                "periods": table_data.get("periods", []),
                "items": {}
            }
            for item in table_data["line_items"]:
                stmt["items"][item["key"]] = {
                    "label": item["label"],
                    "values": item["values"]
                }
            filing_entry[stmt_name] = stmt

        # Also include other notable tables (segment data, etc.)
        other_tables = [t for t in filing["tables"]
                        if t not in [statements[k] for k in statements if statements[k]]]
        if other_tables:
            filing_entry["other_tables"] = []
            for t in other_tables[:5]:  # Limit to top 5 other tables
                filing_entry["other_tables"].append({
                    "classification": t["classification"],
                    "header": t.get("header_text", ""),
                    "item_count": len(t["line_items"]),
                    "items": {item["key"]: {"label": item["label"], "values": item["values"]}
                              for item in t["line_items"]}
                })

        output["filings"].append(filing_entry)

    # Sort by filing date descending
    output["filings"].sort(key=lambda f: f["filing_date"], reverse=True)

    return output


def main():
    parser = argparse.ArgumentParser(
        description="Extract financial data from SEC filing HTML files"
    )
    parser.add_argument(
        "--input-dir", required=True,
        help="Directory containing SEC filing HTML files (searched recursively)"
    )
    parser.add_argument(
        "--output-file", required=True,
        help="Path to save the extracted JSON data"
    )
    parser.add_argument(
        "--filing-types", default="10-K,10-Q,10-KA,10-QA",
        help="Comma-separated filing types to process (default: all)"
    )

    args = parser.parse_args()
    input_dir = Path(args.input_dir)

    if not input_dir.exists():
        print(f"ERROR: Input directory not found: {input_dir}")
        sys.exit(1)

    # Find all HTML files
    html_files = sorted(input_dir.rglob("*.html"))
    if not html_files:
        print(f"ERROR: No HTML files found in {input_dir}")
        sys.exit(1)

    print(f"Found {len(html_files)} HTML file(s) in {input_dir}")
    print()

    # Process each filing
    all_filings = []
    for filepath in html_files:
        print(f"  Processing {filepath.name}...", end=" ", flush=True)
        try:
            filing_data = process_filing(filepath)
            table_count = len(filing_data["tables"])
            stmts = identify_consolidated_statements(filing_data)
            found = [k for k, v in stmts.items() if v is not None]
            print(f"OK ({table_count} tables, found: {', '.join(found) if found else 'none'})")
            all_filings.append(filing_data)
        except Exception as e:
            print(f"ERROR: {e}")

    # Build structured output
    print(f"\nAssembling structured output...")
    output = build_structured_output(all_filings)

    # Save
    output_path = Path(args.output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(json.dumps(output, indent=2))
    print(f"Saved to: {output_path}")

    # Summary
    print(f"\n{'='*50}")
    print(f"Extraction complete")
    print(f"  Filings processed: {output['filings_processed']}")
    annual_count = sum(1 for f in output["filings"] if f["filing_type"] == "10-K")
    quarterly_count = sum(1 for f in output["filings"] if f["filing_type"] == "10-Q")
    print(f"  Annual (10-K): {annual_count}")
    print(f"  Quarterly (10-Q): {quarterly_count}")
    print(f"  Output: {output_path}")
    print(f"{'='*50}")


if __name__ == "__main__":
    main()
