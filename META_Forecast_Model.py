#!/usr/bin/env python3
"""
Meta Platforms (META) Forecast Model Builder
Creates an editable Excel forecasting model per specifications
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Create workbook
wb = Workbook()
ws = wb.active
ws.title = "META Forecast Model"

# Turn off gridlines
ws.sheet_view.showGridLines = False

# ============================================================================
# HISTORICAL DATA (in millions USD)
# ============================================================================

# Annual historical data
historical_data = {
    # Years
    'years': [2015, 2016, 2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024],

    # Revenue
    'revenue': [17928, 27638, 40653, 55838, 70697, 85965, 117929, 116609, 134902, 164501],

    # Cost of Revenue (estimated for earlier years based on margins)
    'cost_of_revenue': [2867, 3789, 5454, 9355, 12770, 16692, 22649, 25249, 25959, 30161],

    # Gross Profit = Revenue - Cost of Revenue
    'gross_profit': [15061, 23849, 35199, 46483, 57927, 69273, 95280, 91360, 108943, 134340],

    # Operating Expenses breakdown
    'rd': [4816, 5919, 7754, 10273, 13600, 18447, 24655, 35338, 38483, 43873],  # R&D
    'marketing': [2725, 3772, 4725, 7846, 9876, 11591, 14043, 15262, 12228, 11351],  # Marketing & Sales
    'ga': [1295, 1731, 2517, 3451, 5363, 6564, 9829, 11816, 11408, 9742],  # G&A

    # Pre-Tax Income
    'pretax_income': [5618, 12521, 20589, 27939, 23335, 33671, 47284, 27714, 46844, 77688],

    # Net Income
    'net_income': [3688, 10217, 15934, 22112, 18485, 29146, 39370, 23200, 39098, 62360],

    # Diluted Shares Outstanding (millions)
    'shares': [2853, 2925, 2956, 2921, 2876, 2888, 2839, 2702, 2629, 2614],

    # Reported EPS (diluted)
    'eps_reported': [1.29, 3.49, 5.39, 7.57, 6.43, 10.09, 13.77, 8.59, 14.87, 23.86],
}

# Quarterly historical data (Q1'23 - Q4'24 actuals, Q1'25-Q4'26 projections)
quarterly_data = {
    'quarters': ["Q1 '23", "Q2 '23", "Q3 '23", "Q4 '23", "Q1 '24", "Q2 '24", "Q3 '24", "Q4 '24",
                 "Q1 '25", "Q2 '25", "Q3 '25", "Q4 '25", "Q1 '26", "Q2 '26", "Q3 '26", "Q4 '26"],

    # Actual quarterly revenue (Q1'23-Q4'24)
    'revenue': [28645, 31999, 34146, 40111, 36455, 39071, 40589, 48385, None, None, None, None, None, None, None, None],

    # Actual quarterly gross profit
    'gross_profit': [22929, 25866, 27892, 32256, 29839, 32290, 33376, 38835, None, None, None, None, None, None, None, None],

    # Actual quarterly R&D
    'rd': [9380, 9545, 9190, 10368, 9980, 10537, 11177, 12179, None, None, None, None, None, None, None, None],

    # Actual quarterly Marketing
    'marketing': [3085, 2858, 2880, 3405, 2650, 2647, 3058, 2996, None, None, None, None, None, None, None, None],

    # Actual quarterly G&A
    'ga': [2741, 3035, 2711, 2921, 2407, 2401, 2460, 2474, None, None, None, None, None, None, None, None],

    # Actual quarterly Pre-Tax Income
    'pretax_income': [7650, 10406, 13035, 15753, 14792, 16687, 17594, 28615, None, None, None, None, None, None, None, None],

    # Actual quarterly Net Income
    'net_income': [5709, 7788, 11583, 14017, 12369, 13465, 15688, 20838, None, None, None, None, None, None, None, None],

    # Actual quarterly Shares
    'shares': [2640, 2637, 2626, 2613, 2609, 2610, 2617, 2621, None, None, None, None, None, None, None, None],

    # Reported quarterly EPS
    'eps_reported': [2.20, 2.98, 4.39, 5.33, 4.71, 5.16, 6.03, 8.02, None, None, None, None, None, None, None, None],
}

# ============================================================================
# COLUMN SETUP
# ============================================================================

# Column A: Narrow blank column
ws.column_dimensions['A'].width = 3

# Column B: Row labels
ws.column_dimensions['B'].width = 28

# Column C: Text overflow (very narrow)
ws.column_dimensions['C'].width = 2

# Annual columns start at D (2015-2030 = 16 years)
annual_start_col = 4  # Column D
annual_years = list(range(2015, 2031))  # 2015-2030
num_annual_cols = len(annual_years)

# Set annual column widths
for i in range(num_annual_cols):
    col_letter = get_column_letter(annual_start_col + i)
    ws.column_dimensions[col_letter].width = 12

# Divider column after 2030
divider_col = annual_start_col + num_annual_cols
ws.column_dimensions[get_column_letter(divider_col)].width = 2

# Quarterly columns start after divider
quarterly_start_col = divider_col + 1
num_quarterly_cols = 16  # Q1'23 through Q4'26

# Set quarterly column widths
for i in range(num_quarterly_cols):
    col_letter = get_column_letter(quarterly_start_col + i)
    ws.column_dimensions[col_letter].width = 11

# ============================================================================
# NUMBER FORMATS
# ============================================================================
major_line_format = '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)'
eps_format = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)'
pct_format = '_(* 0%_);_(* (0%);_(* "-"_);_(@_)'

# ============================================================================
# STYLES
# ============================================================================
header_font = Font(bold=True)
blue_font = Font(color="0000FF")  # Blue text for projection assumptions
yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
indent_align = Alignment(indent=1)

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def col_letter(col_num):
    return get_column_letter(col_num)

def get_annual_col(year):
    """Get column number for a given year"""
    if year < 2015 or year > 2030:
        return None
    return annual_start_col + (year - 2015)

def get_quarterly_col(quarter_idx):
    """Get column number for a given quarter index (0-15)"""
    return quarterly_start_col + quarter_idx

def is_projection_year(year):
    """2025-2030 are projection years"""
    return year >= 2025

def is_projection_quarter(quarter_idx):
    """Q1'25 onwards (index 8+) are projections"""
    return quarter_idx >= 8

# ============================================================================
# BUILD THE MODEL
# ============================================================================

current_row = 1

# Title row
ws.cell(row=current_row, column=2, value="META PLATFORMS, INC. - FORECAST MODEL").font = Font(bold=True, size=14)
current_row += 2

# Header row - Years
header_row = current_row
ws.cell(row=header_row, column=2, value="($ in millions, except per share)").font = Font(italic=True, size=9)

# Annual headers
for i, year in enumerate(annual_years):
    col = annual_start_col + i
    ws.cell(row=header_row, column=col, value=year).font = header_font
    ws.cell(row=header_row, column=col).alignment = Alignment(horizontal='center')

# Quarterly headers
quarters = quarterly_data['quarters']
for i, q in enumerate(quarters):
    col = quarterly_start_col + i
    ws.cell(row=header_row, column=col, value=q).font = header_font
    ws.cell(row=header_row, column=col).alignment = Alignment(horizontal='center')

current_row += 1

# ============================================================================
# INCOME STATEMENT SECTION
# ============================================================================

# Track row numbers for formulas
row_map = {}

def add_major_line(row, label, values_annual, values_quarterly, num_format=major_line_format):
    """Add a major line item with annual and quarterly data"""
    ws.cell(row=row, column=2, value=label).font = Font(bold=True)

    # Annual data
    for i, val in enumerate(values_annual):
        col = annual_start_col + i
        cell = ws.cell(row=row, column=col)
        if val is not None:
            cell.value = val
        cell.number_format = num_format

    # Quarterly data
    if values_quarterly:
        for i, val in enumerate(values_quarterly):
            col = quarterly_start_col + i
            cell = ws.cell(row=row, column=col)
            if val is not None:
                cell.value = val
            cell.number_format = num_format

    return row

def add_sub_line(row, label, formula_type, parent_row, margin_base_row=None, rate_base_row=None):
    """Add a sub-line with % calculations"""
    ws.cell(row=row, column=2, value=label).alignment = indent_align

    # Process each annual column
    for i, year in enumerate(annual_years):
        col = annual_start_col + i
        cell = ws.cell(row=row, column=col)
        cell.number_format = pct_format

        if formula_type == 'yoy':
            # YoY growth
            if i > 0:  # Need prior year
                prev_col = col_letter(col - 1)
                curr_col = col_letter(col)
                cell.value = f"=IF({curr_col}{parent_row}=0,0,{curr_col}{parent_row}/{prev_col}{parent_row}-1)"
        elif formula_type == 'margin':
            # Margin = line / revenue
            curr_col = col_letter(col)
            cell.value = f"=IF({curr_col}{margin_base_row}=0,0,{curr_col}{parent_row}/{curr_col}{margin_base_row})"
        elif formula_type == 'rate':
            # Rate = line / base (e.g., tax rate)
            curr_col = col_letter(col)
            cell.value = f"=IF({curr_col}{rate_base_row}=0,0,{curr_col}{parent_row}/{curr_col}{rate_base_row})"

    # Process quarterly columns
    for i in range(num_quarterly_cols):
        col = quarterly_start_col + i
        cell = ws.cell(row=row, column=col)
        cell.number_format = pct_format

        if formula_type == 'yoy':
            # YoY for quarters - compare to same quarter prior year
            if i >= 4:  # Need prior year quarter
                prev_col = col_letter(col - 4)
                curr_col = col_letter(col)
                cell.value = f"=IF({curr_col}{parent_row}=0,0,{curr_col}{parent_row}/{prev_col}{parent_row}-1)"
        elif formula_type == 'margin':
            curr_col = col_letter(col)
            cell.value = f"=IF({curr_col}{margin_base_row}=0,0,{curr_col}{parent_row}/{curr_col}{margin_base_row})"
        elif formula_type == 'rate':
            curr_col = col_letter(col)
            cell.value = f"=IF({curr_col}{rate_base_row}=0,0,{curr_col}{parent_row}/{curr_col}{rate_base_row})"

    return row

# ============================================================================
# 1. REVENUE
# ============================================================================
current_row += 1
revenue_row = current_row
ws.cell(row=revenue_row, column=2, value="Revenue").font = Font(bold=True)

# Historical annual revenue (2015-2024)
for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=revenue_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        # Historical - hardcode
        idx = year - 2015
        if idx < len(historical_data['revenue']):
            cell.value = historical_data['revenue'][idx]
    else:
        # Projection: Revenue = Prior Year * (1 + YoY%)
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        yoy_row = revenue_row + 1
        cell.value = f"={prev_col}{revenue_row}*(1+{curr_col}{yoy_row})"

# Quarterly revenue
for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=revenue_row, column=col)
    cell.number_format = major_line_format

    if i < 8:  # Q1'23-Q4'24 actuals
        if quarterly_data['revenue'][i] is not None:
            cell.value = quarterly_data['revenue'][i]
    else:
        # Projection: same quarter prior year * (1 + YoY%)
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        yoy_row = revenue_row + 1
        cell.value = f"={prev_col}{revenue_row}*(1+{curr_col}{yoy_row})"

row_map['revenue'] = revenue_row

# Revenue % YoY sub-line
current_row += 1
revenue_yoy_row = current_row
ws.cell(row=revenue_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=revenue_yoy_row, column=col)
    cell.number_format = pct_format

    if year <= 2024 and i > 0:
        # Historical - formula
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{revenue_row}=0,0,{curr_col}{revenue_row}/{prev_col}{revenue_row}-1)"
    elif year >= 2025:
        # Projection - hardcoded assumption (blue/yellow)
        # Use ~10% growth assumption based on recent trends
        cell.value = 0.10
        cell.font = blue_font
        cell.fill = yellow_fill

# Quarterly YoY
for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=revenue_yoy_row, column=col)
    cell.number_format = pct_format

    if i < 8 and i >= 4:  # Q1'24-Q4'24 can show YoY vs Q1'23-Q4'23
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{revenue_row}=0,0,{curr_col}{revenue_row}/{prev_col}{revenue_row}-1)"
    elif i >= 8:
        # Projection - hardcoded
        cell.value = 0.10
        cell.font = blue_font
        cell.fill = yellow_fill

row_map['revenue_yoy'] = revenue_yoy_row
current_row += 1

# ============================================================================
# 2. GROSS PROFIT
# ============================================================================
current_row += 1
gp_row = current_row
ws.cell(row=gp_row, column=2, value="Gross Profit").font = Font(bold=True)

# Historical annual gross profit
for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=gp_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        idx = year - 2015
        if idx < len(historical_data['gross_profit']):
            cell.value = historical_data['gross_profit'][idx]
    else:
        # Projection: GP = Revenue * Margin%
        curr_col = col_letter(col)
        margin_row = gp_row + 2  # GP % Margin row
        cell.value = f"={curr_col}{revenue_row}*{curr_col}{margin_row}"

# Quarterly gross profit
for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=gp_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        if quarterly_data['gross_profit'][i] is not None:
            cell.value = quarterly_data['gross_profit'][i]
    else:
        curr_col = col_letter(col)
        margin_row = gp_row + 2
        cell.value = f"={curr_col}{revenue_row}*{curr_col}{margin_row}"

row_map['gross_profit'] = gp_row

# GP % YoY
current_row += 1
gp_yoy_row = current_row
ws.cell(row=gp_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=gp_yoy_row, column=col)
    cell.number_format = pct_format
    if i > 0:
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{gp_row}=0,0,{curr_col}{gp_row}/{prev_col}{gp_row}-1)"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=gp_yoy_row, column=col)
    cell.number_format = pct_format
    if i >= 4:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{gp_row}=0,0,{curr_col}{gp_row}/{prev_col}{gp_row}-1)"

# GP % Margin
current_row += 1
gp_margin_row = current_row
ws.cell(row=gp_margin_row, column=2, value="% Margin").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=gp_margin_row, column=col)
    cell.number_format = pct_format

    if year <= 2024:
        # Historical - formula
        curr_col = col_letter(col)
        cell.value = f"=IF({curr_col}{revenue_row}=0,0,{curr_col}{gp_row}/{curr_col}{revenue_row})"
    else:
        # Projection - hardcoded (~81% based on 2024)
        cell.value = 0.81
        cell.font = blue_font
        cell.fill = yellow_fill

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=gp_margin_row, column=col)
    cell.number_format = pct_format

    if i < 8:
        curr_col = col_letter(col)
        cell.value = f"=IF({curr_col}{revenue_row}=0,0,{curr_col}{gp_row}/{curr_col}{revenue_row})"
    else:
        cell.value = 0.81
        cell.font = blue_font
        cell.fill = yellow_fill

row_map['gp_margin'] = gp_margin_row
current_row += 1

# ============================================================================
# 3. OPERATING EXPENSES (with sub-lines)
# ============================================================================
current_row += 1
opex_row = current_row
ws.cell(row=opex_row, column=2, value="Operating Expenses").font = Font(bold=True)

# Calculate total OpEx from components for historical
def calc_opex(year_idx):
    if year_idx < len(historical_data['rd']):
        return (historical_data['rd'][year_idx] +
                historical_data['marketing'][year_idx] +
                historical_data['ga'][year_idx])
    return None

# Annual OpEx
for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=opex_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        idx = year - 2015
        opex_val = calc_opex(idx)
        if opex_val:
            cell.value = opex_val
    else:
        # Projection: OpEx = Prior Year * (1 + YoY%)
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        opex_yoy_row_ref = opex_row + 2  # Will be defined below
        cell.value = f"={prev_col}{opex_row}*(1+{curr_col}{opex_yoy_row_ref})"

# Quarterly OpEx
for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=opex_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        rd = quarterly_data['rd'][i] or 0
        mkt = quarterly_data['marketing'][i] or 0
        ga = quarterly_data['ga'][i] or 0
        cell.value = rd + mkt + ga
    else:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        opex_yoy_row_ref = opex_row + 2
        cell.value = f"={prev_col}{opex_row}*(1+{curr_col}{opex_yoy_row_ref})"

row_map['opex'] = opex_row

# OpEx % YoY
current_row += 1
opex_yoy_row = current_row
ws.cell(row=opex_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=opex_yoy_row, column=col)
    cell.number_format = pct_format

    if year <= 2024 and i > 0:
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{opex_row}=0,0,{curr_col}{opex_row}/{prev_col}{opex_row}-1)"
    elif year >= 2025:
        # Projection - hardcoded (~8% based on recent)
        cell.value = 0.08
        cell.font = blue_font
        cell.fill = yellow_fill

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=opex_yoy_row, column=col)
    cell.number_format = pct_format

    if i < 8 and i >= 4:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{opex_row}=0,0,{curr_col}{opex_row}/{prev_col}{opex_row}-1)"
    elif i >= 8:
        cell.value = 0.08
        cell.font = blue_font
        cell.fill = yellow_fill

# OpEx % Revenue
current_row += 1
opex_rev_row = current_row
ws.cell(row=opex_rev_row, column=2, value="% Revenue").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=opex_rev_row, column=col)
    cell.number_format = pct_format
    curr_col = col_letter(col)
    cell.value = f"=IF({curr_col}{revenue_row}=0,0,{curr_col}{opex_row}/{curr_col}{revenue_row})"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=opex_rev_row, column=col)
    cell.number_format = pct_format
    curr_col = col_letter(col)
    cell.value = f"=IF({curr_col}{revenue_row}=0,0,{curr_col}{opex_row}/{curr_col}{revenue_row})"

current_row += 1

# ============================================================================
# INDIVIDUAL OPEX LINES (R&D, Marketing, G&A)
# ============================================================================

# R&D
current_row += 1
rd_row = current_row
ws.cell(row=rd_row, column=2, value="Research & Development").alignment = indent_align

# We'll allocate projected OpEx to R&D, Marketing, G&A based on historical mix
# Average mix from 2022-2024: R&D ~60%, Marketing ~18%, G&A ~17%

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=rd_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        idx = year - 2015
        if idx < len(historical_data['rd']):
            cell.value = historical_data['rd'][idx]
    else:
        # Projection: R&D = OpEx * 0.68 (based on 2024 mix)
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{opex_row}*0.68"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=rd_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        if quarterly_data['rd'][i] is not None:
            cell.value = quarterly_data['rd'][i]
    else:
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{opex_row}*0.68"

# Marketing & Sales
current_row += 1
mkt_row = current_row
ws.cell(row=mkt_row, column=2, value="Marketing & Sales").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=mkt_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        idx = year - 2015
        if idx < len(historical_data['marketing']):
            cell.value = historical_data['marketing'][idx]
    else:
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{opex_row}*0.17"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=mkt_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        if quarterly_data['marketing'][i] is not None:
            cell.value = quarterly_data['marketing'][i]
    else:
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{opex_row}*0.17"

# G&A
current_row += 1
ga_row = current_row
ws.cell(row=ga_row, column=2, value="General & Administrative").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=ga_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        idx = year - 2015
        if idx < len(historical_data['ga']):
            cell.value = historical_data['ga'][idx]
    else:
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{opex_row}*0.15"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=ga_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        if quarterly_data['ga'][i] is not None:
            cell.value = quarterly_data['ga'][i]
    else:
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{opex_row}*0.15"

current_row += 1

# ============================================================================
# 4. TOTAL OPERATING EXPENSES
# ============================================================================
current_row += 1
total_opex_row = current_row
ws.cell(row=total_opex_row, column=2, value="Total Operating Expenses").font = Font(bold=True)

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=total_opex_row, column=col)
    cell.number_format = major_line_format
    curr_col = col_letter(col)
    cell.value = f"={curr_col}{rd_row}+{curr_col}{mkt_row}+{curr_col}{ga_row}"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=total_opex_row, column=col)
    cell.number_format = major_line_format
    curr_col = col_letter(col)
    cell.value = f"={curr_col}{rd_row}+{curr_col}{mkt_row}+{curr_col}{ga_row}"

row_map['total_opex'] = total_opex_row

# Total OpEx % YoY
current_row += 1
total_opex_yoy_row = current_row
ws.cell(row=total_opex_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=total_opex_yoy_row, column=col)
    cell.number_format = pct_format
    if i > 0:
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{total_opex_row}=0,0,{curr_col}{total_opex_row}/{prev_col}{total_opex_row}-1)"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=total_opex_yoy_row, column=col)
    cell.number_format = pct_format
    if i >= 4:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{total_opex_row}=0,0,{curr_col}{total_opex_row}/{prev_col}{total_opex_row}-1)"

# Total OpEx % Revenue
current_row += 1
total_opex_rev_row = current_row
ws.cell(row=total_opex_rev_row, column=2, value="% Revenue").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=total_opex_rev_row, column=col)
    cell.number_format = pct_format
    curr_col = col_letter(col)
    cell.value = f"=IF({curr_col}{revenue_row}=0,0,{curr_col}{total_opex_row}/{curr_col}{revenue_row})"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=total_opex_rev_row, column=col)
    cell.number_format = pct_format
    curr_col = col_letter(col)
    cell.value = f"=IF({curr_col}{revenue_row}=0,0,{curr_col}{total_opex_row}/{curr_col}{revenue_row})"

current_row += 1

# ============================================================================
# 5. EBIT (Operating Income)
# ============================================================================
current_row += 1
ebit_row = current_row
ws.cell(row=ebit_row, column=2, value="EBIT").font = Font(bold=True)

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=ebit_row, column=col)
    cell.number_format = major_line_format
    curr_col = col_letter(col)
    cell.value = f"={curr_col}{gp_row}-{curr_col}{total_opex_row}"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=ebit_row, column=col)
    cell.number_format = major_line_format
    curr_col = col_letter(col)
    cell.value = f"={curr_col}{gp_row}-{curr_col}{total_opex_row}"

row_map['ebit'] = ebit_row

# EBIT % YoY
current_row += 1
ebit_yoy_row = current_row
ws.cell(row=ebit_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=ebit_yoy_row, column=col)
    cell.number_format = pct_format
    if i > 0:
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{ebit_row}=0,0,{curr_col}{ebit_row}/{prev_col}{ebit_row}-1)"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=ebit_yoy_row, column=col)
    cell.number_format = pct_format
    if i >= 4:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{ebit_row}=0,0,{curr_col}{ebit_row}/{prev_col}{ebit_row}-1)"

# EBIT % Margin
current_row += 1
ebit_margin_row = current_row
ws.cell(row=ebit_margin_row, column=2, value="% Margin").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=ebit_margin_row, column=col)
    cell.number_format = pct_format
    curr_col = col_letter(col)
    cell.value = f"=IF({curr_col}{revenue_row}=0,0,{curr_col}{ebit_row}/{curr_col}{revenue_row})"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=ebit_margin_row, column=col)
    cell.number_format = pct_format
    curr_col = col_letter(col)
    cell.value = f"=IF({curr_col}{revenue_row}=0,0,{curr_col}{ebit_row}/{curr_col}{revenue_row})"

current_row += 1

# ============================================================================
# 6. OTHER INCOME/EXPENSE
# ============================================================================
current_row += 1
other_row = current_row
ws.cell(row=other_row, column=2, value="Other Income/Expense").font = Font(bold=True)

# For historical: Other = EBIT - Pre-Tax (or calculate from reported values)
# For projection: hardcode to 0

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=other_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        # Historical: Other = Pre-Tax - EBIT (since Pre-Tax = EBIT + Other)
        # We have pre-tax data, so: Other = Pre-Tax - EBIT
        idx = year - 2015
        if idx < len(historical_data['pretax_income']):
            pretax = historical_data['pretax_income'][idx]
            # Calculate EBIT from GP - OpEx for this year
            gp = historical_data['gross_profit'][idx]
            opex = (historical_data['rd'][idx] +
                    historical_data['marketing'][idx] +
                    historical_data['ga'][idx])
            ebit_val = gp - opex
            other_val = pretax - ebit_val
            cell.value = other_val
    else:
        # Projection: hardcode to 0
        cell.value = 0

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=other_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        # Historical quarterly
        pretax = quarterly_data['pretax_income'][i] or 0
        rd = quarterly_data['rd'][i] or 0
        mkt = quarterly_data['marketing'][i] or 0
        ga = quarterly_data['ga'][i] or 0
        gp = quarterly_data['gross_profit'][i] or 0
        ebit_val = gp - (rd + mkt + ga)
        cell.value = pretax - ebit_val
    else:
        cell.value = 0

row_map['other'] = other_row
current_row += 1

# ============================================================================
# 7. PRE-TAX INCOME
# ============================================================================
current_row += 1
pretax_row = current_row
ws.cell(row=pretax_row, column=2, value="Pre-Tax Income").font = Font(bold=True)

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=pretax_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        idx = year - 2015
        if idx < len(historical_data['pretax_income']):
            cell.value = historical_data['pretax_income'][idx]
    else:
        # Projection: Pre-Tax = EBIT + Other
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{ebit_row}+{curr_col}{other_row}"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=pretax_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        if quarterly_data['pretax_income'][i] is not None:
            cell.value = quarterly_data['pretax_income'][i]
    else:
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{ebit_row}+{curr_col}{other_row}"

row_map['pretax'] = pretax_row

# Pre-Tax % YoY
current_row += 1
pretax_yoy_row = current_row
ws.cell(row=pretax_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=pretax_yoy_row, column=col)
    cell.number_format = pct_format
    if i > 0:
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{pretax_row}=0,0,{curr_col}{pretax_row}/{prev_col}{pretax_row}-1)"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=pretax_yoy_row, column=col)
    cell.number_format = pct_format
    if i >= 4:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{pretax_row}=0,0,{curr_col}{pretax_row}/{prev_col}{pretax_row}-1)"

current_row += 1

# ============================================================================
# 8. TAXES
# ============================================================================
current_row += 1
taxes_row = current_row
ws.cell(row=taxes_row, column=2, value="Taxes").font = Font(bold=True)

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=taxes_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        # Historical: Taxes = Pre-Tax - Net Income
        idx = year - 2015
        if idx < len(historical_data['pretax_income']):
            pretax = historical_data['pretax_income'][idx]
            net = historical_data['net_income'][idx]
            cell.value = pretax - net
    else:
        # Projection: Taxes = Pre-Tax * Tax Rate
        curr_col = col_letter(col)
        tax_rate_row = taxes_row + 1
        cell.value = f"={curr_col}{pretax_row}*{curr_col}{tax_rate_row}"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=taxes_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        pretax = quarterly_data['pretax_income'][i] or 0
        net = quarterly_data['net_income'][i] or 0
        cell.value = pretax - net
    else:
        curr_col = col_letter(col)
        tax_rate_row = taxes_row + 1
        cell.value = f"={curr_col}{pretax_row}*{curr_col}{tax_rate_row}"

row_map['taxes'] = taxes_row

# Taxes % Rate
current_row += 1
tax_rate_row = current_row
ws.cell(row=tax_rate_row, column=2, value="% Rate").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=tax_rate_row, column=col)
    cell.number_format = pct_format

    if year <= 2024:
        # Historical - formula
        curr_col = col_letter(col)
        cell.value = f"=IF({curr_col}{pretax_row}=0,0,{curr_col}{taxes_row}/{curr_col}{pretax_row})"
    else:
        # Projection - hardcoded (~20% effective rate)
        cell.value = 0.20
        cell.font = blue_font
        cell.fill = yellow_fill

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=tax_rate_row, column=col)
    cell.number_format = pct_format

    if i < 8:
        curr_col = col_letter(col)
        cell.value = f"=IF({curr_col}{pretax_row}=0,0,{curr_col}{taxes_row}/{curr_col}{pretax_row})"
    else:
        cell.value = 0.20
        cell.font = blue_font
        cell.fill = yellow_fill

row_map['tax_rate'] = tax_rate_row
current_row += 1

# ============================================================================
# 9. NET INCOME
# ============================================================================
current_row += 1
ni_row = current_row
ws.cell(row=ni_row, column=2, value="Net Income").font = Font(bold=True)

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=ni_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        idx = year - 2015
        if idx < len(historical_data['net_income']):
            cell.value = historical_data['net_income'][idx]
    else:
        # Projection: Net Income = Pre-Tax - Taxes
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{pretax_row}-{curr_col}{taxes_row}"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=ni_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        if quarterly_data['net_income'][i] is not None:
            cell.value = quarterly_data['net_income'][i]
    else:
        curr_col = col_letter(col)
        cell.value = f"={curr_col}{pretax_row}-{curr_col}{taxes_row}"

row_map['net_income'] = ni_row

# Net Income % YoY
current_row += 1
ni_yoy_row = current_row
ws.cell(row=ni_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=ni_yoy_row, column=col)
    cell.number_format = pct_format
    if i > 0:
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{ni_row}=0,0,{curr_col}{ni_row}/{prev_col}{ni_row}-1)"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=ni_yoy_row, column=col)
    cell.number_format = pct_format
    if i >= 4:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{ni_row}=0,0,{curr_col}{ni_row}/{prev_col}{ni_row}-1)"

current_row += 1

# ============================================================================
# 10. SHARES OUTSTANDING
# ============================================================================
current_row += 1
shares_row = current_row
ws.cell(row=shares_row, column=2, value="Shares Outstanding").font = Font(bold=True)

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=shares_row, column=col)
    cell.number_format = major_line_format

    if year <= 2024:
        idx = year - 2015
        if idx < len(historical_data['shares']):
            cell.value = historical_data['shares'][idx]
    else:
        # Projection: Shares = Prior Year * (1 + YoY%)
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        shares_yoy_row = shares_row + 1
        cell.value = f"={prev_col}{shares_row}*(1+{curr_col}{shares_yoy_row})"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=shares_row, column=col)
    cell.number_format = major_line_format

    if i < 8:
        if quarterly_data['shares'][i] is not None:
            cell.value = quarterly_data['shares'][i]
    else:
        # Use prior year same quarter
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        shares_yoy_row = shares_row + 1
        cell.value = f"={prev_col}{shares_row}*(1+{curr_col}{shares_yoy_row})"

row_map['shares'] = shares_row

# Shares % YoY
current_row += 1
shares_yoy_row = current_row
ws.cell(row=shares_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=shares_yoy_row, column=col)
    cell.number_format = pct_format

    if year <= 2024 and i > 0:
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{shares_row}=0,0,{curr_col}{shares_row}/{prev_col}{shares_row}-1)"
    elif year >= 2025:
        # Projection - hardcoded (~-2% for buybacks)
        cell.value = -0.02
        cell.font = blue_font
        cell.fill = yellow_fill

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=shares_yoy_row, column=col)
    cell.number_format = pct_format

    if i < 8 and i >= 4:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{shares_row}=0,0,{curr_col}{shares_row}/{prev_col}{shares_row}-1)"
    elif i >= 8:
        cell.value = -0.02
        cell.font = blue_font
        cell.fill = yellow_fill

row_map['shares_yoy'] = shares_yoy_row
current_row += 1

# ============================================================================
# 11. EPS
# ============================================================================
current_row += 1
eps_row = current_row
ws.cell(row=eps_row, column=2, value="EPS").font = Font(bold=True)

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=eps_row, column=col)
    cell.number_format = eps_format
    curr_col = col_letter(col)
    cell.value = f"={curr_col}{ni_row}/{curr_col}{shares_row}"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=eps_row, column=col)
    cell.number_format = eps_format
    curr_col = col_letter(col)
    cell.value = f"={curr_col}{ni_row}/{curr_col}{shares_row}"

row_map['eps'] = eps_row

# EPS % YoY
current_row += 1
eps_yoy_row = current_row
ws.cell(row=eps_yoy_row, column=2, value="% YoY").alignment = indent_align

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=eps_yoy_row, column=col)
    cell.number_format = pct_format
    if i > 0:
        prev_col = col_letter(col - 1)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{eps_row}=0,0,{curr_col}{eps_row}/{prev_col}{eps_row}-1)"

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=eps_yoy_row, column=col)
    cell.number_format = pct_format
    if i >= 4:
        prev_col = col_letter(col - 4)
        curr_col = col_letter(col)
        cell.value = f"=IF({prev_col}{eps_row}=0,0,{curr_col}{eps_row}/{prev_col}{eps_row}-1)"

current_row += 1

# ============================================================================
# 12. EPS CHECK
# ============================================================================
current_row += 1
eps_check_row = current_row
ws.cell(row=eps_check_row, column=2, value="EPS Check (Reported)").font = Font(bold=True)

for i, year in enumerate(annual_years):
    col = annual_start_col + i
    cell = ws.cell(row=eps_check_row, column=col)
    cell.number_format = eps_format

    if year <= 2024:
        idx = year - 2015
        if idx < len(historical_data['eps_reported']):
            cell.value = historical_data['eps_reported'][idx]
    # Leave blank for projection years

for i in range(num_quarterly_cols):
    col = quarterly_start_col + i
    cell = ws.cell(row=eps_check_row, column=col)
    cell.number_format = eps_format

    if i < 8:
        if quarterly_data['eps_reported'][i] is not None:
            cell.value = quarterly_data['eps_reported'][i]
    # Leave blank for projection quarters

row_map['eps_check'] = eps_check_row

# ============================================================================
# SAVE WORKBOOK
# ============================================================================
output_path = "/home/user/anthropic-claude-code/META_Forecast_Model.xlsx"
wb.save(output_path)
print(f"Model saved to: {output_path}")
print("Model generation complete!")
