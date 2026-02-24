#!/usr/bin/env python3
"""
Quarterly Financial Spread Builder
Creates an IB-style quarterly historical financial spread in Excel
from extracted SEC filing data (10-Q + 10-K).
"""

import argparse
import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------------------------
# Style constants (same as annual spread)
# ---------------------------------------------------------------------------
BLUE_FONT = Font(name="Arial", size=10, color="0000FF")
BLACK_FONT = Font(name="Arial", size=10, color="000000")
BOLD_FONT = Font(name="Arial", size=10, bold=True, color="000000")
BOLD_BLUE = Font(name="Arial", size=10, bold=True, color="0000FF")
HEADER_FONT = Font(name="Arial", size=11, bold=True, color="000000")
TITLE_FONT = Font(name="Arial", size=13, bold=True, color="000000")
UNITS_FONT = Font(name="Arial", size=9, italic=True, color="666666")
FY_HEADER_FONT = Font(name="Arial", size=10, bold=True, color="333333")

RIGHT_ALIGN = Alignment(horizontal="right", vertical="center")
LEFT_ALIGN = Alignment(horizontal="left", vertical="center", indent=1)
LEFT_ALIGN_INDENT = Alignment(horizontal="left", vertical="center", indent=2)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center")

THIN_BOTTOM = Border(bottom=Side(style="thin"))
DOUBLE_BOTTOM = Border(bottom=Side(style="double"))
HEADER_BORDER = Border(bottom=Side(style="medium"))
FY_SEPARATOR = Border(left=Side(style="thin", color="CCCCCC"))

NUM_FMT = '#,##0.0;(#,##0.0);"-"'
PCT_FMT = '0.0%;(0.0%);"-"'
PER_SHARE_FMT = '$#,##0.00;($#,##0.00);"-"'

LIGHT_GRAY_FILL = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")


# ---------------------------------------------------------------------------
# Line item mappings
# ---------------------------------------------------------------------------
IS_MAPPING = [
    ("Revenue", ["revenues", "total_revenues", "net_revenues", "revenue"]),
    ("Cost of Sales", ["cost_of_sales", "cost_of_revenues", "cost_of_goods_sold", "total_cost_of_sales"]),
    ("_GROSS_PROFIT", []),
    ("SG&A Expense", ["selling_general_and_administrative_expense", "selling_general_and_administrative"]),
    ("Other (Income) / Expense", ["other_income_expense", "other_expense", "other_income"]),
    ("_OPERATING_INCOME", []),
    ("Income Before Income Taxes", ["income_before_income_taxes", "income_before_provision_for_income_taxes", "pretax_income"]),
    ("Income Tax Expense", ["income_tax_expense", "provision_for_income_taxes", "income_taxes"]),
    ("Net Income", ["net_income", "net_income_loss"]),
    ("Net Income Attr. to NCI", ["net_income_attributable_to_noncontrolling_interests", "noncontrolling_interests"]),
    ("Net Income Attr. to Company", ["net_income_attributable_to_dr_horton_inc", "net_income_attributable_to_common_stockholders"]),
    ("_SPACER", []),
    ("EPS - Basic", ["basic", "earnings_per_share_basic"]),
    ("EPS - Diluted", ["diluted", "earnings_per_share_diluted"]),
    ("Shares Outstanding - Basic", ["basic_2", "basic_shares", "weighted_average_shares_basic"]),
    ("Shares Outstanding - Diluted", ["diluted_2", "diluted_shares", "weighted_average_shares_diluted"]),
]

BS_MAPPING = [
    ("Cash and Cash Equivalents", ["cash_and_cash_equivalents", "cash_cash_equivalents_and_restricted_cash", "total_cash_cash_equivalents_and_restricted_cash"]),
    ("Inventories", ["total_inventory", "inventories", "inventory"]),
    ("Mortgage Loans Held for Sale", ["mortgage_loans_held_for_sale"]),
    ("Other Assets", ["other_assets", "other_current_assets"]),
    ("Property and Equipment, net", ["property_and_equipment_net", "property_plant_and_equipment_net"]),
    ("Goodwill", ["goodwill"]),
    ("Total Assets", ["total_assets"]),
    ("_SPACER", []),
    ("Accounts Payable", ["accounts_payable"]),
    ("Accrued Expenses & Other Liab.", ["accrued_expenses_and_other_liabilities", "accrued_liabilities"]),
    ("Notes Payable / LT Debt", ["notes_payable", "longterm_debt", "long_term_debt"]),
    ("Total Liabilities", ["total_liabilities"]),
    ("_SPACER2", []),
    ("Stockholders' Equity", ["stockholders_equity", "total_stockholders_equity"]),
    ("Noncontrolling Interests", ["noncontrolling_interests"]),
    ("Total Equity", ["total_equity"]),
    ("Total Liabilities and Equity", ["total_liabilities_and_equity"]),
]

CF_MAPPING = [
    ("Net Income", ["net_income"]),
    ("D&A", ["depreciation_and_amortization", "depreciation"]),
    ("Stock-based Compensation", ["stockbased_compensation_expense", "stock_based_compensation"]),
    ("Deferred Income Taxes", ["deferred_income_taxes"]),
    ("Other Operating Adj.", ["inventory_and_land_option_charges", "other_adjustments"]),
    ("Net Cash from Operations", ["net_cash_provided_by_operating_activities", "cash_provided_by_operating_activities"]),
    ("_SPACER", []),
    ("Capital Expenditures", ["expenditures_for_property_and_equipment", "capital_expenditures"]),
    ("Acquisitions", ["payments_related_to_business_acquisitions_net_of_cash_acquired", "acquisitions_net_of_cash_acquired"]),
    ("Other Investing", ["proceeds_from_sale_of_assets", "other_investing_activities"]),
    ("Net Cash from Investing", ["net_cash_used_in_investing_activities", "net_cash_from_investing_activities"]),
    ("_SPACER2", []),
    ("Debt Proceeds", ["proceeds_from_notes_payable", "proceeds_from_longterm_debt"]),
    ("Debt Repayment", ["repayment_of_notes_payable", "repayments_of_longterm_debt"]),
    ("Dividends Paid", ["cash_dividends_paid", "dividends_paid"]),
    ("Share Repurchases", ["repurchases_of_common_stock", "share_repurchases"]),
    ("Other Financing", ["net_other_financing_activities", "other_financing_activities"]),
    ("Net Cash from Financing", ["net_cash_used_in_financing_activities", "net_cash_from_financing_activities"]),
    ("_SPACER3", []),
    ("Net Change in Cash", ["net_decrease_increase_in_cash_cash_equivalents_and_restricted_cash", "net_increase_decrease_in_cash"]),
    ("Beginning Cash Balance", ["cash_cash_equivalents_and_restricted_cash_at_beginning_of_year", "cash_at_beginning_of_period"]),
    ("Ending Cash Balance", ["cash_cash_equivalents_and_restricted_cash_at_end_of_year", "cash_at_end_of_period"]),
]


# ---------------------------------------------------------------------------
# Quarter mapping
# ---------------------------------------------------------------------------
def classify_quarter(filing_date: str, header: str) -> tuple[str, int, str]:
    """
    Determine the fiscal quarter from a 10-Q filing.
    Returns (fiscal_year, quarter_number, period_label).

    DR Horton FY ends Sep 30:
      Q1 = Oct-Dec (filed ~Jan)
      Q2 = Jan-Mar (filed ~Apr)
      Q3 = Apr-Jun (filed ~Jul)
    """
    header_lower = header.lower()

    # Determine calendar quarter from header
    if "december" in header_lower:
        # Q1 of NEXT fiscal year (FY ending Sep of the following year)
        # "Three Months Ended December 31, 2025" -> Q1 FY2026
        year_match = re.findall(r'20\d{2}', header)
        if year_match:
            cal_year = int(year_match[0])
            fy = cal_year + 1  # Dec 2025 = Q1 FY2026 (ending Sep 2026)
            # Actually for DR Horton, Dec quarter is Q1 of the FY ending next Sep
            # But we typically label by the FY year, e.g., Q1 FY2026
            return str(fy), 1, f"Q1 FY{fy}"
    elif "march" in header_lower:
        year_match = re.findall(r'20\d{2}', header)
        if year_match:
            cal_year = int(year_match[0])
            fy = cal_year  # Mar 2025 = Q2 FY2025 (ending Sep 2025)
            return str(fy), 2, f"Q2 FY{fy}"
    elif "june" in header_lower:
        year_match = re.findall(r'20\d{2}', header)
        if year_match:
            cal_year = int(year_match[0])
            fy = cal_year  # Jun 2025 = Q3 FY2025 (ending Sep 2025)
            return str(fy), 3, f"Q3 FY{fy}"

    # Fallback: use filing date month
    month = int(filing_date.split("-")[1])
    year = int(filing_date.split("-")[0])
    if month in (1, 2):  # Q1 filing (Dec quarter)
        return str(year), 1, f"Q1 FY{year}"
    elif month in (4, 5):  # Q2 filing (Mar quarter)
        return str(year), 2, f"Q2 FY{year}"
    elif month in (7, 8):  # Q3 filing (Jun quarter)
        return str(year), 3, f"Q3 FY{year}"

    return str(year), 0, f"?? FY{year}"


def fuzzy_match_key(target_keys: list[str], available_keys: dict) -> str | None:
    """Find the best matching key from available extracted data."""
    for tk in target_keys:
        if tk in available_keys:
            return tk
        for ak in available_keys:
            if tk in ak or ak in tk:
                return ak
    return None


def extract_quarterly_value(filing: dict, statement: str, mapping: list, use_prior: bool = False) -> dict:
    """
    Extract QUARTERLY (Three Months) values from a 10-Q filing.
    Values array ordering:
      Q1 (2 values):  [curr_q, prior_q]
      Q2/Q3 (4 values): [curr_q, prior_q, curr_ytd, prior_ytd]

    use_prior=True extracts the prior-year same quarter (values[1]), which lets us
    recover an extra year of quarterly history from already-downloaded filings.
    """
    stmt_data = filing.get(statement)
    if not stmt_data:
        return {}

    items = stmt_data.get("items", {})
    result = {}
    idx = 1 if use_prior else 0

    for display_label, keys in mapping:
        if display_label.startswith("_"):
            continue
        matched_key = fuzzy_match_key(keys, items)
        if matched_key and matched_key in items:
            values = items[matched_key]["values"]
            result[display_label] = values[idx] if len(values) > idx else None
        else:
            result[display_label] = None

    return result


def extract_bs_quarterly_value(filing: dict, mapping: list, use_prior: bool = False) -> dict:
    """
    Extract balance sheet values from a 10-Q filing.
    BS has 2 values: [current_quarter_end, prior_fy_end].
    use_prior=True returns the prior FY year-end BS (useful for Q4 approximation).
    """
    stmt_data = filing.get("balance_sheet")
    if not stmt_data:
        return {}

    items = stmt_data.get("items", {})
    result = {}
    idx = 1 if use_prior else 0

    for display_label, keys in mapping:
        if display_label.startswith("_"):
            continue
        matched_key = fuzzy_match_key(keys, items)
        if matched_key and matched_key in items:
            values = items[matched_key]["values"]
            result[display_label] = values[idx] if len(values) > idx else None
        else:
            result[display_label] = None

    return result


def build_quarterly_data(filings: list[dict], years: int = None,
                         start_fy: int = None, end_fy: int = None) -> list[dict]:
    """
    Build quarterly data from all filings.

    Supports two range modes:
      - start_fy / end_fy: explicit fiscal year bounds (e.g., 2021-2025)
      - years: take the N most recent fiscal years (fallback)

    Also extracts prior-year quarter data from each 10-Q's comparison column,
    which lets us recover one extra year of history without additional downloads.
    Returns a list of quarter dicts sorted chronologically.
    """
    quarterly_filings = [f for f in filings if f["filing_type"] in ("10-Q", "10-QA")]
    annual_filings = [f for f in filings if f["filing_type"] in ("10-K", "10-KA")]

    # Track quarters by (fy, q_num) to avoid duplicates; prefer direct filings over prior-year extractions
    quarter_map: dict[tuple, dict] = {}

    def add_quarter(fy, q_num, q_info, is_prior_year=False):
        key = (fy, q_num)
        if key not in quarter_map or (not is_prior_year and quarter_map[key].get("is_prior_year_extract")):
            quarter_map[key] = q_info

    for filing in quarterly_filings:
        is_data = filing.get("income_statement", {})
        header = is_data.get("header", "")

        # --- Current quarter (values[0]) ---
        fy, q_num, label = classify_quarter(filing["filing_date"], header)
        if q_num != 0:
            q_info = {
                "fy": fy,
                "q_num": q_num,
                "label": label,
                "filing_date": filing["filing_date"],
                "is_data": extract_quarterly_value(filing, "income_statement", IS_MAPPING, use_prior=False),
                "bs_data": extract_bs_quarterly_value(filing, BS_MAPPING, use_prior=False),
                "cf_data": extract_quarterly_value(filing, "cash_flow", CF_MAPPING, use_prior=False),
            }
            add_quarter(fy, q_num, q_info, is_prior_year=False)

        # --- Prior-year same quarter (values[1]) — gives one extra year of history ---
        prior_fy = str(int(fy) - 1)
        prior_label = f"Q{q_num} FY{prior_fy}"
        prior_q_info = {
            "fy": prior_fy,
            "q_num": q_num,
            "label": prior_label,
            "filing_date": filing["filing_date"],
            "is_data": extract_quarterly_value(filing, "income_statement", IS_MAPPING, use_prior=True),
            # BS prior col = prior FY year-end, only useful for Q1 (=Sep 30 prev year)
            "bs_data": extract_bs_quarterly_value(filing, BS_MAPPING, use_prior=(q_num == 1)),
            "cf_data": extract_quarterly_value(filing, "cash_flow", CF_MAPPING, use_prior=True),
            "is_prior_year_extract": True,
        }
        # Only add if the prior-year quarter actually has data
        if any(v is not None for v in prior_q_info["is_data"].values()):
            add_quarter(prior_fy, q_num, prior_q_info, is_prior_year=True)

    # For Q4: back into it from annual 10-K minus Q1+Q2+Q3
    for annual in annual_filings:
        is_data = annual.get("income_statement", {})
        fy_periods = is_data.get("periods", [])
        if not fy_periods:
            continue
        fy = fy_periods[0]  # Most recent year in the annual filing

        # Check if we already have Q1-Q3 for this FY
        fy_quarters = [q for q in quarter_map.values() if q["fy"] == fy]
        q_nums_present = {q["q_num"] for q in fy_quarters}

        if {1, 2, 3}.issubset(q_nums_present) and 4 not in q_nums_present:
            # Back into Q4
            q4_is = {}
            q4_cf = {}

            # Get annual values (first value in the array = most recent year)
            for display_label, keys in IS_MAPPING:
                if display_label.startswith("_"):
                    continue
                ann_items = annual.get("income_statement", {}).get("items", {})
                matched_key = fuzzy_match_key(keys, ann_items)
                if matched_key and matched_key in ann_items:
                    ann_val = ann_items[matched_key]["values"][0]
                    q1_val = next((q["is_data"].get(display_label) for q in fy_quarters if q["q_num"] == 1), None)
                    q2_val = next((q["is_data"].get(display_label) for q in fy_quarters if q["q_num"] == 2), None)
                    q3_val = next((q["is_data"].get(display_label) for q in fy_quarters if q["q_num"] == 3), None)
                    if ann_val is not None and all(v is not None for v in [q1_val, q2_val, q3_val]):
                        q4_is[display_label] = round(ann_val - q1_val - q2_val - q3_val, 1)
                    else:
                        q4_is[display_label] = None
                else:
                    q4_is[display_label] = None

            for display_label, keys in CF_MAPPING:
                if display_label.startswith("_"):
                    continue
                ann_items = annual.get("cash_flow", {}).get("items", {})
                matched_key = fuzzy_match_key(keys, ann_items)
                if matched_key and matched_key in ann_items:
                    ann_val = ann_items[matched_key]["values"][0]
                    q1_val = next((q["cf_data"].get(display_label) for q in fy_quarters if q["q_num"] == 1), None)
                    q2_val = next((q["cf_data"].get(display_label) for q in fy_quarters if q["q_num"] == 2), None)
                    q3_val = next((q["cf_data"].get(display_label) for q in fy_quarters if q["q_num"] == 3), None)
                    if ann_val is not None and all(v is not None for v in [q1_val, q2_val, q3_val]):
                        q4_cf[display_label] = round(ann_val - q1_val - q2_val - q3_val, 1)
                    else:
                        q4_cf[display_label] = None
                else:
                    q4_cf[display_label] = None

            # Q4 BS = the FY-end BS from the 10-K (first value)
            q4_bs = {}
            for display_label, keys in BS_MAPPING:
                if display_label.startswith("_"):
                    continue
                ann_items = annual.get("balance_sheet", {}).get("items", {})
                matched_key = fuzzy_match_key(keys, ann_items)
                if matched_key and matched_key in ann_items:
                    q4_bs[display_label] = ann_items[matched_key]["values"][0]
                else:
                    q4_bs[display_label] = None

            quarter_map[(fy, 4)] = {
                "fy": fy,
                "q_num": 4,
                "label": f"Q4 FY{fy}",
                "filing_date": annual["filing_date"],
                "is_data": q4_is,
                "bs_data": q4_bs,
                "cf_data": q4_cf,
                "is_backed_into": True,
            }

    quarters = list(quarter_map.values())
    quarters.sort(key=lambda q: (q["fy"], q["q_num"]))

    # Filter by range
    if start_fy is not None and end_fy is not None:
        quarters = [q for q in quarters if start_fy <= int(q["fy"]) <= end_fy]
    elif start_fy is not None:
        quarters = [q for q in quarters if int(q["fy"]) >= start_fy]
    elif end_fy is not None:
        quarters = [q for q in quarters if int(q["fy"]) <= end_fy]
    elif years is not None and quarters:
        all_fys = sorted(set(q["fy"] for q in quarters), reverse=True)
        keep_fys = set(all_fys[:years])
        quarters = [q for q in quarters if q["fy"] in keep_fys]

    return quarters


def write_quarterly_sheet(wb: Workbook, sheet_name: str, company_name: str,
                          quarters: list[dict], mapping: list,
                          data_key: str):
    """Write a quarterly financial statement sheet."""
    ws = wb.create_sheet(title=sheet_name)

    num_cols = len(quarters)
    ws.column_dimensions["A"].width = 38
    for i in range(num_cols):
        ws.column_dimensions[get_column_letter(i + 2)].width = 14

    row = 1
    ws.cell(row=row, column=1, value=company_name).font = TITLE_FONT
    row += 1
    ws.cell(row=row, column=1, value=f"{sheet_name} (Quarterly)").font = HEADER_FONT
    row += 1
    ws.cell(row=row, column=1, value="($ in millions, except per share data)").font = UNITS_FONT
    row += 1

    # FY grouping row
    row += 1
    fy_row = row
    ws.cell(row=row, column=1, value="Fiscal Year").font = FY_HEADER_FONT
    current_fy = None
    fy_start_col = None

    def _write_fy_header(fy, start_col, end_col):
        label = f"FY{fy}"
        ws.cell(row=fy_row, column=start_col, value=label).font = FY_HEADER_FONT
        ws.cell(row=fy_row, column=start_col).alignment = CENTER_ALIGN
        if end_col > start_col:
            ws.merge_cells(start_row=fy_row, start_column=start_col,
                           end_row=fy_row, end_column=end_col)

    for i, q in enumerate(quarters):
        col = i + 2
        if q["fy"] != current_fy:
            if current_fy is not None and fy_start_col is not None:
                _write_fy_header(current_fy, fy_start_col, col - 1)
            current_fy = q["fy"]
            fy_start_col = col
            # Add a light left border at FY boundaries
            for r in range(1, 100):
                ws.cell(row=r, column=col).border = FY_SEPARATOR
    # Last FY group
    if current_fy and fy_start_col:
        _write_fy_header(current_fy, fy_start_col, num_cols + 1)

    row += 1

    # Quarter headers
    ws.cell(row=row, column=1, value="Quarter").font = BOLD_FONT
    ws.cell(row=row, column=1).border = HEADER_BORDER
    for i, q in enumerate(quarters):
        cell = ws.cell(row=row, column=i + 2, value=f"Q{q['q_num']}")
        cell.font = BOLD_FONT
        cell.alignment = CENTER_ALIGN
        cell.border = HEADER_BORDER
        if q.get("is_backed_into"):
            # Mark backed-into Q4 with italic
            cell.font = Font(name="Arial", size=10, bold=True, italic=True, color="000000")
    row += 1

    # Data rows
    for display_label, keys in mapping:
        if display_label.startswith("_SPACER"):
            row += 1
            continue

        if display_label.startswith("_GROSS_PROFIT"):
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
                for i in range(num_cols):
                    col_letter = get_column_letter(i + 2)
                    cell = ws.cell(row=row, column=i + 2,
                                   value=f"={col_letter}{rev_row}-{col_letter}{cogs_row}")
                    cell.font = BLACK_FONT
                    cell.number_format = NUM_FMT
                    cell.alignment = RIGHT_ALIGN
            for i in range(num_cols + 1):
                ws.cell(row=row, column=i + 1).border = THIN_BOTTOM
            row += 1
            continue

        if display_label.startswith("_OPERATING_INCOME"):
            ws.cell(row=row, column=1, value="Operating Income").font = BOLD_FONT
            gp_row = sga_row = other_row = None
            for r in range(1, row):
                val = ws.cell(row=r, column=1).value
                if val == "Gross Profit":
                    gp_row = r
                elif val == "SG&A Expense":
                    sga_row = r
                elif val == "Other (Income) / Expense":
                    other_row = r
            if gp_row and sga_row:
                for i in range(num_cols):
                    col_letter = get_column_letter(i + 2)
                    formula = f"={col_letter}{gp_row}-{col_letter}{sga_row}"
                    if other_row:
                        formula += f"-{col_letter}{other_row}"
                    cell = ws.cell(row=row, column=i + 2, value=formula)
                    cell.font = BLACK_FONT
                    cell.number_format = NUM_FMT
                    cell.alignment = RIGHT_ALIGN
            for i in range(num_cols + 1):
                ws.cell(row=row, column=i + 1).border = THIN_BOTTOM
            row += 1
            continue

        is_total = any(kw in display_label.lower() for kw in
                       ["total", "net income", "net cash", "ending cash", "net change"])
        is_per_share = "eps" in display_label.lower()
        is_shares = "shares" in display_label.lower()

        label_cell = ws.cell(row=row, column=1, value=display_label)
        if is_total:
            label_cell.font = BOLD_FONT
            label_cell.alignment = LEFT_ALIGN
        else:
            label_cell.font = Font(name="Arial", size=10)
            label_cell.alignment = LEFT_ALIGN_INDENT

        for i, q in enumerate(quarters):
            q_data = q.get(data_key, {})
            val = q_data.get(display_label)
            cell = ws.cell(row=row, column=i + 2)

            if val is not None:
                cell.value = val
                cell.font = BLUE_FONT if not is_total else BOLD_BLUE
                # Mark backed-into Q4 values differently
                if q.get("is_backed_into") and data_key != "bs_data":
                    cell.font = Font(name="Arial", size=10, italic=True, color="0000FF")
                if is_per_share:
                    cell.number_format = PER_SHARE_FMT
                else:
                    cell.number_format = NUM_FMT
            cell.alignment = RIGHT_ALIGN

            if is_total:
                cell.border = DOUBLE_BOTTOM

        if is_total:
            label_cell.border = DOUBLE_BOTTOM

        row += 1

    return ws


def write_quarterly_summary(wb: Workbook, company_name: str, quarters: list[dict]):
    """Summary tab with cross-sheet references."""
    ws = wb.create_sheet(title="Summary")
    num_cols = len(quarters)

    ws.column_dimensions["A"].width = 35
    for i in range(num_cols):
        ws.column_dimensions[get_column_letter(i + 2)].width = 14

    row = 1
    ws.cell(row=row, column=1, value=company_name).font = TITLE_FONT
    row += 1
    ws.cell(row=row, column=1, value="Quarterly Financial Summary").font = HEADER_FONT
    row += 1
    ws.cell(row=row, column=1, value="($ in millions, except per share data)").font = UNITS_FONT
    row += 2

    # Quarter headers
    ws.cell(row=row, column=1, value="Quarter").font = BOLD_FONT
    ws.cell(row=row, column=1).border = HEADER_BORDER
    header_row = row
    for i, q in enumerate(quarters):
        cell = ws.cell(row=row, column=i + 2, value=q["label"])
        cell.font = BOLD_FONT
        cell.alignment = CENTER_ALIGN
        cell.border = HEADER_BORDER
    row += 1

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
    ]

    for label, source_sheet, is_header in metrics:
        if not label:
            row += 1
            continue
        cell = ws.cell(row=row, column=1, value=label)
        if is_header:
            cell.font = BOLD_FONT
            cell.border = THIN_BOTTOM
            for i in range(num_cols):
                ws.cell(row=row, column=i + 2).border = THIN_BOTTOM
        else:
            cell.font = Font(name="Arial", size=10)
            cell.alignment = LEFT_ALIGN_INDENT
            if source_sheet:
                src_ws = wb[source_sheet]
                src_row = None
                for r in range(1, src_ws.max_row + 1):
                    if src_ws.cell(row=r, column=1).value == label:
                        src_row = r
                        break
                if src_row:
                    for i in range(num_cols):
                        col_letter = get_column_letter(i + 2)
                        ref = f"='{source_sheet}'!{col_letter}{src_row}"
                        c = ws.cell(row=row, column=i + 2, value=ref)
                        c.font = BLACK_FONT
                        c.number_format = NUM_FMT
                        c.alignment = RIGHT_ALIGN
        row += 1

    return ws


def main():
    parser = argparse.ArgumentParser(
        description="Build a quarterly IB-style financial spread"
    )
    parser.add_argument("--input-file", required=True, help="Extracted JSON data path")
    parser.add_argument("--output-file", required=True, help="Output .xlsx path")
    parser.add_argument("--company-name", default="Company", help="Company name for headers")
    parser.add_argument("--years", type=int, default=None,
                        help="Number of most-recent fiscal years to include (default: all)")
    parser.add_argument("--start-fy", type=int, default=None,
                        help="First fiscal year to include (e.g. 2021). Use with --end-fy.")
    parser.add_argument("--end-fy", type=int, default=None,
                        help="Last fiscal year to include (e.g. 2025). Use with --start-fy.")

    args = parser.parse_args()

    # Derive years from start/end if not explicitly given
    if args.start_fy and args.end_fy and args.years is None:
        args.years = args.end_fy - args.start_fy + 1

    with open(args.input_file) as f:
        data = json.load(f)

    filings = data.get("filings", [])
    print(f"Building quarterly spread for {args.company_name}...")
    if args.start_fy and args.end_fy:
        print(f"  Range: FY{args.start_fy} – FY{args.end_fy}")
    print(f"  Total filings: {len(filings)}")

    quarters = build_quarterly_data(filings, years=args.years,
                                    start_fy=args.start_fy, end_fy=args.end_fy)
    print(f"  Quarters assembled: {len(quarters)}")
    for q in quarters:
        backed = " (backed into)" if q.get("is_backed_into") else ""
        print(f"    {q['label']}{backed}")

    wb = Workbook()
    wb.remove(wb.active)

    print("  Building Income Statement...")
    write_quarterly_sheet(wb, "Income Statement", args.company_name, quarters, IS_MAPPING, "is_data")

    print("  Building Balance Sheet...")
    write_quarterly_sheet(wb, "Balance Sheet", args.company_name, quarters, BS_MAPPING, "bs_data")

    print("  Building Cash Flow Statement...")
    write_quarterly_sheet(wb, "Cash Flow", args.company_name, quarters, CF_MAPPING, "cf_data")

    print("  Building Summary...")
    write_quarterly_summary(wb, args.company_name, quarters)

    output_path = Path(args.output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))

    print(f"\n{'='*50}")
    print(f"Quarterly spread complete")
    print(f"  Company: {args.company_name}")
    print(f"  Quarters: {quarters[0]['label']} — {quarters[-1]['label']}")
    print(f"  Tabs: Income Statement, Balance Sheet, Cash Flow, Summary")
    print(f"  Output: {output_path}")
    print(f"  Note: Q4 values (italic) are backed into from annual 10-K minus Q1-Q3")
    print(f"{'='*50}")


if __name__ == "__main__":
    main()
