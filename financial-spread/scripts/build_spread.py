#!/usr/bin/env python3
"""
Financial Spread Builder
Creates an IB-style historical financial spread in Excel from extracted SEC filing data.
"""

import argparse
import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------------------------
# Style constants
# ---------------------------------------------------------------------------
BLUE_FONT = Font(name="Arial", size=10, color="0000FF")
BLACK_FONT = Font(name="Arial", size=10, color="000000")
BOLD_FONT = Font(name="Arial", size=10, bold=True, color="000000")
BOLD_BLUE = Font(name="Arial", size=10, bold=True, color="0000FF")
HEADER_FONT = Font(name="Arial", size=11, bold=True, color="000000")
TITLE_FONT = Font(name="Arial", size=13, bold=True, color="000000")
UNITS_FONT = Font(name="Arial", size=9, italic=True, color="666666")

RIGHT_ALIGN = Alignment(horizontal="right", vertical="center")
LEFT_ALIGN = Alignment(horizontal="left", vertical="center", indent=1)
LEFT_ALIGN_INDENT = Alignment(horizontal="left", vertical="center", indent=2)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center")

THIN_BOTTOM = Border(bottom=Side(style="thin"))
DOUBLE_BOTTOM = Border(bottom=Side(style="double"))
THIN_TOP_BOTTOM = Border(top=Side(style="thin"), bottom=Side(style="thin"))
HEADER_BORDER = Border(bottom=Side(style="medium"))

NUM_FMT = '#,##0.0;(#,##0.0);"-"'
NUM_FMT_WHOLE = '#,##0;(#,##0);"-"'
PCT_FMT = '0.0%;(0.0%);"-"'
PER_SHARE_FMT = '$#,##0.00;($#,##0.00);"-"'
RATIO_FMT = '0.0x;(0.0x);"-"'

LIGHT_GRAY_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")


# ---------------------------------------------------------------------------
# Line item mapping — maps extracted keys to standardized categories
# ---------------------------------------------------------------------------
# Each entry: (display_label, [possible_keys_from_extraction])
IS_MAPPING = [
    ("Revenue", ["revenues", "total_revenues", "net_revenues", "revenue", "net_revenue", "total_revenue", "net_sales", "total_net_revenues"]),
    ("Cost of Sales", ["cost_of_sales", "cost_of_revenues", "cost_of_goods_sold", "total_cost_of_sales", "cost_of_revenue"]),
    ("_GROSS_PROFIT", []),  # Calculated
    ("SG&A Expense", ["selling_general_and_administrative_expense", "selling_general_and_administrative", "sga", "sg_and_a", "selling_general_and_administrative_expenses"]),
    ("Other (Income) / Expense", ["other_income_expense", "other_expense", "other_income", "other_income_expense_net"]),
    ("_OPERATING_INCOME", []),  # Calculated
    ("Income Before Income Taxes", ["income_before_income_taxes", "income_before_provision_for_income_taxes", "income_loss_before_income_taxes", "pretax_income"]),
    ("Income Tax Expense", ["income_tax_expense", "provision_for_income_taxes", "income_taxes", "income_tax_provision"]),
    ("Net Income", ["net_income", "net_income_loss"]),
    ("Net Income Attributable to NCI", ["net_income_attributable_to_noncontrolling_interests", "noncontrolling_interests", "net_income_loss_attributable_to_noncontrolling_interest"]),
    ("Net Income Attributable to Company", ["net_income_attributable_to_dr_horton_inc", "net_income_attributable_to_common_stockholders", "net_income_attributable_to_company"]),
    ("_SPACER", []),
    ("EPS - Basic", ["basic", "earnings_per_share_basic", "basic_earnings_per_share", "net_income_per_common_share_basic", "net_income_per_share_attributable_to_basic"]),
    ("EPS - Diluted", ["diluted", "earnings_per_share_diluted", "diluted_earnings_per_share", "net_income_per_common_share_diluted", "net_income_per_share_attributable_to_diluted"]),
    ("Shares Outstanding - Basic", ["basic_2", "basic_shares", "weighted_average_shares_basic", "weighted_average_number_of_shares_basic"]),
    ("Shares Outstanding - Diluted", ["diluted_2", "diluted_shares", "weighted_average_shares_diluted", "weighted_average_number_of_shares_diluted"]),
]

BS_MAPPING = [
    ("Cash and Cash Equivalents", ["cash_and_cash_equivalents", "cash_cash_equivalents_and_restricted_cash", "total_cash_cash_equivalents_and_restricted_cash", "cash"]),
    ("Inventories", ["total_inventory", "inventories", "inventory", "inventories_net"]),
    ("Mortgage Loans Held for Sale", ["mortgage_loans_held_for_sale"]),
    ("Other Current Assets", ["other_assets", "other_current_assets", "prepaid_expenses_and_other_current_assets"]),
    ("Property and Equipment, net", ["property_and_equipment_net", "property_plant_and_equipment_net", "ppe_net"]),
    ("Goodwill", ["goodwill"]),
    ("Deferred Income Taxes", ["deferred_income_taxes_net_of_valuation_allowance_of__146_million_and__149_million_at_september_30_2025_and_2024_respectively", "deferred_income_taxes", "deferred_tax_assets"]),
    ("Total Assets", ["total_assets"]),
    ("_SPACER", []),
    ("Accounts Payable", ["accounts_payable"]),
    ("Accrued Expenses and Other Liabilities", ["accrued_expenses_and_other_liabilities", "accrued_liabilities", "accrued_expenses"]),
    ("Notes Payable / Long-term Debt", ["notes_payable", "longterm_debt", "long_term_debt", "total_debt"]),
    ("Total Liabilities", ["total_liabilities"]),
    ("_SPACER2", []),
    ("Common Stock", ["common_stock"]),
    ("Additional Paid-in Capital", ["additional_paidin_capital", "additional_paid_in_capital"]),
    ("Retained Earnings", ["retained_earnings"]),
    ("Treasury Stock", ["treasury_stock"]),
    ("Stockholders' Equity", ["stockholders_equity", "total_stockholders_equity"]),
    ("Noncontrolling Interests", ["noncontrolling_interests"]),
    ("Total Equity", ["total_equity"]),
    ("Total Liabilities and Equity", ["total_liabilities_and_equity"]),
]

CF_MAPPING = [
    ("Net Income", ["net_income"]),
    ("Depreciation & Amortization", ["depreciation_and_amortization", "depreciation", "depreciation_amortization"]),
    ("Stock-based Compensation", ["stockbased_compensation_expense", "stock_based_compensation", "share_based_compensation"]),
    ("Deferred Income Taxes", ["deferred_income_taxes"]),
    ("Other Operating Adjustments", ["inventory_and_land_option_charges", "other_adjustments"]),
    ("Changes in Working Capital", []),  # Will aggregate remaining operating items
    ("Net Cash from Operations", ["net_cash_provided_by_operating_activities", "cash_provided_by_operating_activities", "net_cash_from_operating_activities"]),
    ("_SPACER", []),
    ("Capital Expenditures", ["expenditures_for_property_and_equipment", "capital_expenditures", "purchases_of_property_and_equipment"]),
    ("Acquisitions", ["payments_related_to_business_acquisitions_net_of_cash_acquired", "acquisitions_net_of_cash_acquired", "business_acquisitions"]),
    ("Other Investing Activities", ["proceeds_from_sale_of_assets", "other_investing_activities"]),
    ("Net Cash from Investing", ["net_cash_used_in_investing_activities", "net_cash_from_investing_activities"]),
    ("_SPACER2", []),
    ("Debt Proceeds", ["proceeds_from_notes_payable", "proceeds_from_longterm_debt", "proceeds_from_issuance_of_debt"]),
    ("Debt Repayment", ["repayment_of_notes_payable", "repayments_of_longterm_debt", "repayment_of_debt"]),
    ("Dividends Paid", ["cash_dividends_paid", "dividends_paid", "payments_of_dividends"]),
    ("Share Repurchases", ["repurchases_of_common_stock", "share_repurchases", "treasury_stock_repurchases"]),
    ("Other Financing Activities", ["net_other_financing_activities", "other_financing_activities"]),
    ("Net Cash from Financing", ["net_cash_used_in_financing_activities", "net_cash_from_financing_activities"]),
    ("_SPACER3", []),
    ("Net Change in Cash", ["net_decrease_increase_in_cash_cash_equivalents_and_restricted_cash", "net_increase_decrease_in_cash", "net_change_in_cash"]),
    ("Beginning Cash Balance", ["cash_cash_equivalents_and_restricted_cash_at_beginning_of_year", "cash_at_beginning_of_period"]),
    ("Ending Cash Balance", ["cash_cash_equivalents_and_restricted_cash_at_end_of_year", "cash_at_end_of_period"]),
]


def fuzzy_match_key(target_keys: list[str], available_keys: dict) -> str | None:
    """Find the best matching key from available extracted data."""
    for tk in target_keys:
        if tk in available_keys:
            return tk
        # Try partial match
        for ak in available_keys:
            if tk in ak or ak in tk:
                return ak
    return None


def get_annual_data(filings: list[dict], num_years: int) -> list[dict]:
    """Extract annual (10-K) filing data, sorted by date, limited to num_years."""
    annual = [f for f in filings if f["filing_type"] in ("10-K", "10-KA")]
    annual.sort(key=lambda f: f["filing_date"], reverse=True)
    return annual[:num_years]


def get_quarterly_data(filings: list[dict], num_quarters: int = 8) -> list[dict]:
    """Extract quarterly (10-Q) filing data."""
    quarterly = [f for f in filings if f["filing_type"] in ("10-Q", "10-QA")]
    quarterly.sort(key=lambda f: f["filing_date"], reverse=True)
    return quarterly[:num_quarters]


def extract_periods_and_values(filing: dict, statement: str, mapping: list) -> dict:
    """
    Extract values for each mapped line item from a filing's statement.
    Returns dict of {label: [values_per_period]}
    """
    stmt_data = filing.get(statement)
    if not stmt_data:
        return {}

    items = stmt_data.get("items", {})
    periods = stmt_data.get("periods", [])
    result = {"_periods": periods}

    for display_label, keys in mapping:
        if display_label.startswith("_"):
            continue
        matched_key = fuzzy_match_key(keys, items)
        if matched_key and matched_key in items:
            result[display_label] = items[matched_key]["values"]
        else:
            result[display_label] = [None] * len(periods)

    return result


def build_period_columns(annual_filings: list[dict], statement: str, mapping: list) -> tuple[list[str], dict]:
    """
    Build column headers and data from annual filings.
    Uses the most recent filing's multi-year data first, then fills gaps from older filings.
    Returns (period_labels, {line_item_label: {period: value}})
    """
    all_data = {}  # {period: {label: value}}

    # Process filings from most recent to oldest
    for filing in annual_filings:
        extracted = extract_periods_and_values(filing, statement, mapping)
        periods = extracted.get("_periods", [])

        for label in extracted:
            if label == "_periods":
                continue
            values = extracted[label]
            for i, period in enumerate(periods):
                if i < len(values) and values[i] is not None:
                    if period not in all_data:
                        all_data[period] = {}
                    # Don't overwrite — prefer most recent filing's values
                    if label not in all_data[period]:
                        all_data[period][label] = values[i]

    # Sort periods chronologically
    sorted_periods = sorted(all_data.keys())

    # Build output
    line_items = {}
    for display_label, keys in mapping:
        if display_label.startswith("_"):
            line_items[display_label] = {}
            continue
        line_items[display_label] = {}
        for period in sorted_periods:
            line_items[display_label][period] = all_data.get(period, {}).get(display_label)

    return sorted_periods, line_items


def write_statement_sheet(wb: Workbook, sheet_name: str, company_name: str,
                          periods: list[str], line_items: dict, mapping: list,
                          formulas: dict = None):
    """Write a financial statement to an Excel sheet with IB formatting."""
    ws = wb.create_sheet(title=sheet_name)

    # Column widths
    ws.column_dimensions["A"].width = 45
    for i, _ in enumerate(periods):
        col_letter = get_column_letter(i + 2)
        ws.column_dimensions[col_letter].width = 16

    row = 1

    # Title
    ws.cell(row=row, column=1, value=company_name).font = TITLE_FONT
    row += 1
    ws.cell(row=row, column=1, value=sheet_name).font = HEADER_FONT
    row += 1
    ws.cell(row=row, column=1, value="($ in millions, except per share data)").font = UNITS_FONT
    row += 1

    # Period headers
    row += 1
    ws.cell(row=row, column=1, value="Fiscal Year").font = BOLD_FONT
    ws.cell(row=row, column=1).border = HEADER_BORDER
    for i, period in enumerate(periods):
        cell = ws.cell(row=row, column=i + 2, value=f"FY{period}")
        cell.font = BOLD_FONT
        cell.alignment = CENTER_ALIGN
        cell.border = HEADER_BORDER
    row += 1

    # Data rows
    for display_label, keys in mapping:
        if display_label.startswith("_SPACER"):
            row += 1
            continue

        if display_label.startswith("_GROSS_PROFIT"):
            # Formula row: Revenue - COGS
            ws.cell(row=row, column=1, value="Gross Profit").font = BOLD_FONT
            rev_row = None
            cogs_row = None
            for r in range(1, row):
                val = ws.cell(row=r, column=1).value
                if val == "Revenue":
                    rev_row = r
                elif val == "Cost of Sales":
                    cogs_row = r
            if rev_row and cogs_row:
                for i in range(len(periods)):
                    col = get_column_letter(i + 2)
                    cell = ws.cell(row=row, column=i + 2, value=f"={col}{rev_row}-{col}{cogs_row}")
                    cell.font = BLACK_FONT
                    cell.number_format = NUM_FMT
                    cell.alignment = RIGHT_ALIGN
            for i in range(len(periods) + 1):
                ws.cell(row=row, column=i + 1).border = THIN_BOTTOM
            row += 1
            continue

        if display_label.startswith("_OPERATING_INCOME"):
            ws.cell(row=row, column=1, value="Operating Income").font = BOLD_FONT
            # Find gross profit and SGA rows
            gp_row = None
            sga_row = None
            other_row = None
            for r in range(1, row):
                val = ws.cell(row=r, column=1).value
                if val == "Gross Profit":
                    gp_row = r
                elif val == "SG&A Expense":
                    sga_row = r
                elif val == "Other (Income) / Expense":
                    other_row = r
            if gp_row and sga_row:
                for i in range(len(periods)):
                    col = get_column_letter(i + 2)
                    formula = f"={col}{gp_row}-{col}{sga_row}"
                    if other_row:
                        formula += f"-{col}{other_row}"
                    cell = ws.cell(row=row, column=i + 2, value=formula)
                    cell.font = BLACK_FONT
                    cell.number_format = NUM_FMT
                    cell.alignment = RIGHT_ALIGN
            for i in range(len(periods) + 1):
                ws.cell(row=row, column=i + 1).border = THIN_BOTTOM
            row += 1
            continue

        # Check if this is a subtotal/total line
        is_total = any(kw in display_label.lower() for kw in
                       ["total", "net income", "net cash", "ending cash", "net change"])
        is_per_share = "eps" in display_label.lower() or "per share" in display_label.lower()
        is_shares = "shares" in display_label.lower()

        label_cell = ws.cell(row=row, column=1, value=display_label)
        if is_total:
            label_cell.font = BOLD_FONT
            label_cell.alignment = LEFT_ALIGN
        else:
            label_cell.font = Font(name="Arial", size=10)
            label_cell.alignment = LEFT_ALIGN_INDENT

        values = line_items.get(display_label, {})
        for i, period in enumerate(periods):
            val = values.get(period)
            cell = ws.cell(row=row, column=i + 2)
            if val is not None:
                cell.value = val
                cell.font = BLUE_FONT if not is_total else BOLD_BLUE
                if is_per_share:
                    cell.number_format = PER_SHARE_FMT
                elif is_shares:
                    cell.number_format = NUM_FMT
                else:
                    cell.number_format = NUM_FMT
            else:
                cell.value = None
            cell.alignment = RIGHT_ALIGN

            if is_total:
                cell.border = DOUBLE_BOTTOM

        if is_total:
            label_cell.border = DOUBLE_BOTTOM

        row += 1

    # Apply formulas from the formulas dict if provided
    if formulas:
        for formula_info in formulas:
            r = formula_info.get("row", row)
            for i in range(len(periods)):
                col = get_column_letter(i + 2)
                cell = ws.cell(row=r, column=i + 2)
                cell.value = formula_info["formula"].format(col=col)
                cell.font = BLACK_FONT

    return ws


def write_summary_sheet(wb: Workbook, company_name: str, periods: list[str]):
    """Create a Summary tab with key metrics and ratios referencing other sheets."""
    ws = wb.create_sheet(title="Summary")

    ws.column_dimensions["A"].width = 35
    for i in range(len(periods)):
        ws.column_dimensions[get_column_letter(i + 2)].width = 16

    row = 1
    ws.cell(row=row, column=1, value=company_name).font = TITLE_FONT
    row += 1
    ws.cell(row=row, column=1, value="Financial Summary").font = HEADER_FONT
    row += 1
    ws.cell(row=row, column=1, value="($ in millions, except per share data)").font = UNITS_FONT
    row += 2

    # Period headers
    ws.cell(row=row, column=1, value="Fiscal Year").font = BOLD_FONT
    ws.cell(row=row, column=1).border = HEADER_BORDER
    for i, period in enumerate(periods):
        cell = ws.cell(row=row, column=i + 2, value=f"FY{period}")
        cell.font = BOLD_FONT
        cell.alignment = CENTER_ALIGN
        cell.border = HEADER_BORDER
    row += 1

    # We'll add cross-sheet references. Need to find row numbers in each sheet.
    # For now, add placeholder labels — the calling script or Claude can fill these
    # with actual cross-sheet formulas after the fact.

    metrics = [
        ("Key Income Metrics", None, True),
        ("Revenue", "Income Statement", False),
        ("Gross Profit", "Income Statement", False),
        ("Operating Income", "Income Statement", False),
        ("Net Income", "Income Statement", False),
        ("", None, False),
        ("Per Share Data", None, True),
        ("EPS - Basic", "Income Statement", False),
        ("EPS - Diluted", "Income Statement", False),
        ("", None, False),
        ("Key Balance Sheet Items", None, True),
        ("Total Assets", "Balance Sheet", False),
        ("Total Liabilities", "Balance Sheet", False),
        ("Total Equity", "Balance Sheet", False),
        ("Cash and Cash Equivalents", "Balance Sheet", False),
        ("", None, False),
        ("Key Cash Flow Items", None, True),
        ("Net Cash from Operations", "Cash Flow", False),
        ("Capital Expenditures", "Cash Flow", False),
        ("Dividends Paid", "Cash Flow", False),
        ("Share Repurchases", "Cash Flow", False),
    ]

    for label, source_sheet, is_header in metrics:
        if not label:
            row += 1
            continue
        cell = ws.cell(row=row, column=1, value=label)
        if is_header:
            cell.font = BOLD_FONT
            cell.border = THIN_BOTTOM
            for i in range(len(periods)):
                ws.cell(row=row, column=i + 2).border = THIN_BOTTOM
        else:
            cell.font = Font(name="Arial", size=10)
            cell.alignment = LEFT_ALIGN_INDENT

            if source_sheet:
                # Find the row in the source sheet
                src_ws = wb[source_sheet]
                src_row = None
                for r in range(1, src_ws.max_row + 1):
                    if src_ws.cell(row=r, column=1).value == label:
                        src_row = r
                        break

                # Build a period-to-column map for the source sheet
                # (sheets may have different period ranges)
                src_period_cols = {}
                for src_col in range(2, src_ws.max_column + 1):
                    header_val = src_ws.cell(row=5, column=src_col).value
                    if header_val and header_val.startswith("FY"):
                        src_period_cols[header_val[2:]] = src_col

                if src_row:
                    for i, period in enumerate(periods):
                        src_col_idx = src_period_cols.get(period)
                        if src_col_idx:
                            src_col_letter = get_column_letter(src_col_idx)
                            ref = f"='{source_sheet}'!{src_col_letter}{src_row}"
                            c = ws.cell(row=row, column=i + 2, value=ref)
                            c.font = BLACK_FONT
                            c.number_format = NUM_FMT
                            c.alignment = RIGHT_ALIGN

        row += 1

    return ws


def main():
    parser = argparse.ArgumentParser(
        description="Build an IB-style financial spread from extracted SEC data"
    )
    parser.add_argument("--input-file", required=True, help="Path to extracted JSON data")
    parser.add_argument("--output-file", required=True, help="Output .xlsx path")
    parser.add_argument("--company-name", default=None, help="Company name for headers")
    parser.add_argument("--years", type=int, default=5, help="Number of annual periods")
    parser.add_argument("--include-quarterly", action="store_true", help="Include quarterly data")

    args = parser.parse_args()

    # Load data
    with open(args.input_file) as f:
        data = json.load(f)

    filings = data.get("filings", [])
    company_name = args.company_name or "Company"

    print(f"Building financial spread for {company_name}...")
    print(f"  Total filings in data: {len(filings)}")

    # Get annual data
    annual = get_annual_data(filings, args.years)
    print(f"  Annual filings (10-K): {len(annual)}")

    # Build workbook
    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # --- Income Statement ---
    print("  Building Income Statement...", flush=True)
    is_periods, is_items = build_period_columns(annual, "income_statement", IS_MAPPING)

    write_statement_sheet(wb, "Income Statement", company_name, is_periods, is_items, IS_MAPPING)

    # --- Balance Sheet ---
    print("  Building Balance Sheet...", flush=True)
    bs_periods, bs_items = build_period_columns(annual, "balance_sheet", BS_MAPPING)
    write_statement_sheet(wb, "Balance Sheet", company_name, bs_periods, bs_items, BS_MAPPING)

    # --- Cash Flow ---
    print("  Building Cash Flow Statement...", flush=True)
    cf_periods, cf_items = build_period_columns(annual, "cash_flow", CF_MAPPING)
    write_statement_sheet(wb, "Cash Flow", company_name, cf_periods, cf_items, CF_MAPPING)

    # --- Summary ---
    print("  Building Summary...", flush=True)
    write_summary_sheet(wb, company_name, is_periods)

    # Save
    output_path = Path(args.output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))

    print(f"\n{'='*50}")
    print(f"Financial spread complete")
    print(f"  Company: {company_name}")
    print(f"  Periods: {', '.join(is_periods)}")
    print(f"  Tabs: Income Statement, Balance Sheet, Cash Flow, Summary")
    print(f"  Output: {output_path}")
    print(f"{'='*50}")


if __name__ == "__main__":
    main()
