"""
MercadoLibre (MELI) Forecast Model Builder
Generates a professional-grade Excel forecasting model
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Create workbook
wb = Workbook()
ws = wb.active
ws.title = "MELI Model"

# Turn off gridlines
ws.sheet_view.showGridLines = False

# ============================================================================
# HISTORICAL DATA (in USD millions except EPS and shares in millions)
# ============================================================================

# Annual historical data
annual_data = {
    # Year: [Revenue, Gross Profit, Product Dev, Sales & Mktg, G&A, Total OpEx, EBIT (calc), Other Inc/Exp (calc), Pre-Tax Inc, Taxes (calc), Net Income, Shares (M), EPS Reported]
    2015: [652, 390, 95, 130, 65, 290, None, None, 110, None, 84, 44.2, 1.90],
    2016: [844, 506, 115, 165, 80, 360, None, None, 135, None, 108, 44.1, 2.45],
    2017: [1189, 713, 155, 230, 105, 490, None, None, 180, None, 134, 44.0, 3.05],
    2018: [1440, 806, 210, 340, 145, 695, None, None, 78, None, 37, 44.3, 0.84],
    2019: [2296, 1148, 340, 600, 235, 1175, None, None, -197, None, -172, 49.4, -3.48],
    2020: [3973, 1986, 475, 900, 375, 1750, None, None, 282, None, 172, 49.8, 3.45],
    2021: [7069, 3010, 710, 1400, 550, 2660, None, None, 204, None, 83, 50.1, 1.66],
    2022: [10780, 5414, 1099, 2245, 850, 4194, None, None, 884, None, 482, 50.5, 9.54],
    2023: [15107, 7590, 1831, 2819, 1050, 5700, None, None, 1616, None, 987, 50.7, 19.47],
    2024: [20777, 9577, 1934, 3820, 1250, 7004, None, None, 2595, None, 1911, 50.7, 37.69],
}

# Quarterly historical data
quarterly_data = {
    # Quarter: [Revenue, Gross Profit, Product Dev, Sales & Mktg, G&A, Total OpEx, EBIT, Other, Pre-Tax, Taxes, Net Income, Shares, EPS Reported]
    "Q1 '23": [3040, 1545, 420, 640, 245, 1305, None, None, 305, None, 201, 50.5, 3.98],
    "Q2 '23": [3425, 1740, 450, 695, 260, 1405, None, None, 390, None, 262, 50.6, 5.16],
    "Q3 '23": [3760, 1910, 470, 730, 270, 1470, None, None, 522, None, 359, 50.7, 7.10],
    "Q4 '23": [4882, 2395, 491, 754, 275, 1520, None, None, 399, None, 165, 50.8, 3.25],
    "Q1 '24": [4332, 2055, 470, 850, 295, 1615, None, None, 540, None, 344, 50.7, 6.78],
    "Q2 '24": [5072, 2395, 480, 925, 310, 1715, None, None, 795, None, 531, 50.7, 10.48],
    "Q3 '24": [5312, 2490, 490, 985, 320, 1795, None, None, 605, None, 397, 50.7, 7.83],
    "Q4 '24": [6061, 2637, 494, 1060, 325, 1879, None, None, 655, None, 639, 50.7, 12.60],
}

# ============================================================================
# COLUMN SETUP
# ============================================================================

# Column A: Narrow navigation column
ws.column_dimensions['A'].width = 2

# Column B: Row labels
ws.column_dimensions['B'].width = 28

# Column C: Text overflow (narrow)
ws.column_dimensions['C'].width = 3

# Years 2015-2030 start at column D
years = list(range(2015, 2031))  # 2015 to 2030
year_cols = {}
col_idx = 4  # Column D
for year in years:
    col_letter = get_column_letter(col_idx)
    year_cols[year] = col_letter
    ws.column_dimensions[col_letter].width = 12
    col_idx += 1

# Divider column after 2030
divider_col = get_column_letter(col_idx)
ws.column_dimensions[divider_col].width = 2
col_idx += 1

# Quarterly columns Q1'23 through Q4'26
quarters = []
for yr in [23, 24, 25, 26]:
    for q in [1, 2, 3, 4]:
        quarters.append(f"Q{q} '{yr:02d}")

quarter_cols = {}
for qtr in quarters:
    col_letter = get_column_letter(col_idx)
    quarter_cols[qtr] = col_letter
    ws.column_dimensions[col_letter].width = 11
    col_idx += 1

# ============================================================================
# NUMBER FORMATS
# ============================================================================

major_fmt = '_(* #,##0_);_(* (#,##0);_(* "–"_);_(@_)'
eps_fmt = '_(* #,##0.00_);_(* (#,##0.00);_(* "–"_);_(@_)'
pct_fmt = '_(* #,##0%_);_(* (#,##0%);_(* "–"_);_(@_)'

# Blue font for projection assumptions
blue_font = Font(color="0000FF")
yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
bold_font = Font(bold=True)
header_font = Font(bold=True)

# ============================================================================
# HEADER ROW
# ============================================================================

header_row = 2

# Company name in row 1
ws['B1'] = "MercadoLibre, Inc. (MELI) - Income Statement Forecast Model"
ws['B1'].font = Font(bold=True, size=14)

# Year headers
for year, col in year_cols.items():
    cell = ws[f'{col}{header_row}']
    cell.value = year
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center')

# Quarter headers
for qtr, col in quarter_cols.items():
    cell = ws[f'{col}{header_row}']
    cell.value = qtr
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center')

# ============================================================================
# ROW STRUCTURE
# ============================================================================

# Define rows - start at row 4
row_map = {}
current_row = 4

def add_major_line(name, indent=0):
    global current_row
    row_map[name] = current_row
    label = "  " * indent + name
    ws[f'B{current_row}'] = label
    ws[f'B{current_row}'].font = Font(bold=True) if indent == 0 else Font()
    current_row += 1
    return row_map[name]

def add_sub_line(name, parent_name, indent=1):
    global current_row
    key = f"{parent_name}_{name}"
    row_map[key] = current_row
    label = "  " * indent + name
    ws[f'B{current_row}'] = label
    ws[f'B{current_row}'].font = Font(italic=True, color="666666")
    current_row += 1
    return row_map[key]

# Build the income statement structure
add_major_line("Revenue")
add_sub_line("% YoY", "Revenue")
current_row += 1  # blank row

add_major_line("Gross Profit")
add_sub_line("% YoY", "Gross Profit")
add_sub_line("% Margin", "Gross Profit")
current_row += 1

add_major_line("Operating Expenses")
add_sub_line("% YoY", "Operating Expenses")
add_sub_line("% Revenue", "Operating Expenses")
current_row += 1

# Individual OpEx lines (indented)
add_major_line("Product Development", indent=1)
add_major_line("Sales & Marketing", indent=1)
add_major_line("General & Administrative", indent=1)
current_row += 1

add_major_line("Total Operating Expenses")
add_sub_line("% YoY", "Total Operating Expenses")
add_sub_line("% Revenue", "Total Operating Expenses")
current_row += 1

add_major_line("EBIT")
add_sub_line("% YoY", "EBIT")
add_sub_line("% Margin", "EBIT")
current_row += 1

add_major_line("Other Income/Expense")
current_row += 1

add_major_line("Pre-Tax Income")
add_sub_line("% YoY", "Pre-Tax Income")
current_row += 1

add_major_line("Taxes")
add_sub_line("% Rate", "Taxes")
current_row += 1

add_major_line("Net Income")
add_sub_line("% YoY", "Net Income")
current_row += 1

add_major_line("Shares Outstanding")
add_sub_line("% YoY", "Shares Outstanding")
current_row += 1

add_major_line("EPS")
add_sub_line("% YoY", "EPS")
current_row += 1

add_major_line("EPS Check")

# ============================================================================
# POPULATE ANNUAL DATA
# ============================================================================

last_actual_year = 2024

def get_prior_year_col(year):
    """Get column for prior year"""
    if year - 1 in year_cols:
        return year_cols[year - 1]
    return None

for year in years:
    col = year_cols[year]
    is_actual = year <= last_actual_year
    is_projection = year > last_actual_year

    if is_actual and year in annual_data:
        data = annual_data[year]
        revenue, gp, prod_dev, sales_mktg, ga, total_opex, _, _, pretax, _, net_inc, shares, eps_check = data

        # Revenue (hardcoded for actuals)
        rev_row = row_map["Revenue"]
        ws[f'{col}{rev_row}'] = revenue
        ws[f'{col}{rev_row}'].number_format = major_fmt

        # Revenue % YoY (formula)
        yoy_row = row_map["Revenue_% YoY"]
        prior_col = get_prior_year_col(year)
        if prior_col:
            ws[f'{col}{yoy_row}'] = f'={col}{rev_row}/{prior_col}{rev_row}-1'
        ws[f'{col}{yoy_row}'].number_format = pct_fmt

        # Gross Profit (hardcoded)
        gp_row = row_map["Gross Profit"]
        ws[f'{col}{gp_row}'] = gp
        ws[f'{col}{gp_row}'].number_format = major_fmt

        # Gross Profit % YoY
        gp_yoy_row = row_map["Gross Profit_% YoY"]
        if prior_col:
            ws[f'{col}{gp_yoy_row}'] = f'={col}{gp_row}/{prior_col}{gp_row}-1'
        ws[f'{col}{gp_yoy_row}'].number_format = pct_fmt

        # Gross Profit % Margin
        gp_margin_row = row_map["Gross Profit_% Margin"]
        ws[f'{col}{gp_margin_row}'] = f'={col}{gp_row}/{col}{rev_row}'
        ws[f'{col}{gp_margin_row}'].number_format = pct_fmt

        # Operating Expenses (hardcoded total)
        opex_row = row_map["Operating Expenses"]
        ws[f'{col}{opex_row}'] = total_opex
        ws[f'{col}{opex_row}'].number_format = major_fmt

        # OpEx % YoY
        opex_yoy_row = row_map["Operating Expenses_% YoY"]
        if prior_col:
            ws[f'{col}{opex_yoy_row}'] = f'={col}{opex_row}/{prior_col}{opex_row}-1'
        ws[f'{col}{opex_yoy_row}'].number_format = pct_fmt

        # OpEx % Revenue
        opex_rev_row = row_map["Operating Expenses_% Revenue"]
        ws[f'{col}{opex_rev_row}'] = f'={col}{opex_row}/{col}{rev_row}'
        ws[f'{col}{opex_rev_row}'].number_format = pct_fmt

        # Individual OpEx lines (hardcoded)
        pd_row = row_map["Product Development"]
        ws[f'{col}{pd_row}'] = prod_dev
        ws[f'{col}{pd_row}'].number_format = major_fmt

        sm_row = row_map["Sales & Marketing"]
        ws[f'{col}{sm_row}'] = sales_mktg
        ws[f'{col}{sm_row}'].number_format = major_fmt

        ga_row = row_map["General & Administrative"]
        ws[f'{col}{ga_row}'] = ga
        ws[f'{col}{ga_row}'].number_format = major_fmt

        # Total Operating Expenses (formula = sum of individual lines)
        tot_opex_row = row_map["Total Operating Expenses"]
        ws[f'{col}{tot_opex_row}'] = f'={col}{pd_row}+{col}{sm_row}+{col}{ga_row}'
        ws[f'{col}{tot_opex_row}'].number_format = major_fmt

        # Total OpEx % YoY
        tot_opex_yoy_row = row_map["Total Operating Expenses_% YoY"]
        if prior_col:
            ws[f'{col}{tot_opex_yoy_row}'] = f'={col}{tot_opex_row}/{prior_col}{tot_opex_row}-1'
        ws[f'{col}{tot_opex_yoy_row}'].number_format = pct_fmt

        # Total OpEx % Revenue
        tot_opex_rev_row = row_map["Total Operating Expenses_% Revenue"]
        ws[f'{col}{tot_opex_rev_row}'] = f'={col}{tot_opex_row}/{col}{rev_row}'
        ws[f'{col}{tot_opex_rev_row}'].number_format = pct_fmt

        # EBIT (formula = Gross Profit - Total OpEx)
        ebit_row = row_map["EBIT"]
        ws[f'{col}{ebit_row}'] = f'={col}{gp_row}-{col}{tot_opex_row}'
        ws[f'{col}{ebit_row}'].number_format = major_fmt

        # EBIT % YoY
        ebit_yoy_row = row_map["EBIT_% YoY"]
        if prior_col:
            ws[f'{col}{ebit_yoy_row}'] = f'=IF({prior_col}{ebit_row}=0,"",{col}{ebit_row}/{prior_col}{ebit_row}-1)'
        ws[f'{col}{ebit_yoy_row}'].number_format = pct_fmt

        # EBIT % Margin
        ebit_margin_row = row_map["EBIT_% Margin"]
        ws[f'{col}{ebit_margin_row}'] = f'={col}{ebit_row}/{col}{rev_row}'
        ws[f'{col}{ebit_margin_row}'].number_format = pct_fmt

        # Pre-Tax Income (hardcoded)
        pretax_row = row_map["Pre-Tax Income"]
        ws[f'{col}{pretax_row}'] = pretax
        ws[f'{col}{pretax_row}'].number_format = major_fmt

        # Other Income/Expense (formula = Pre-Tax - EBIT, shown as positive = expense)
        other_row = row_map["Other Income/Expense"]
        ws[f'{col}{other_row}'] = f'={col}{ebit_row}-{col}{pretax_row}'
        ws[f'{col}{other_row}'].number_format = major_fmt

        # Pre-Tax % YoY
        pretax_yoy_row = row_map["Pre-Tax Income_% YoY"]
        if prior_col:
            ws[f'{col}{pretax_yoy_row}'] = f'=IF({prior_col}{pretax_row}<=0,"",{col}{pretax_row}/{prior_col}{pretax_row}-1)'
        ws[f'{col}{pretax_yoy_row}'].number_format = pct_fmt

        # Net Income (hardcoded)
        ni_row = row_map["Net Income"]
        ws[f'{col}{ni_row}'] = net_inc
        ws[f'{col}{ni_row}'].number_format = major_fmt

        # Taxes (formula = Pre-Tax - Net Income)
        taxes_row = row_map["Taxes"]
        ws[f'{col}{taxes_row}'] = f'={col}{pretax_row}-{col}{ni_row}'
        ws[f'{col}{taxes_row}'].number_format = major_fmt

        # Taxes % Rate
        taxes_rate_row = row_map["Taxes_% Rate"]
        ws[f'{col}{taxes_rate_row}'] = f'=IF({col}{pretax_row}=0,"",{col}{taxes_row}/{col}{pretax_row})'
        ws[f'{col}{taxes_rate_row}'].number_format = pct_fmt

        # Net Income % YoY
        ni_yoy_row = row_map["Net Income_% YoY"]
        if prior_col:
            ws[f'{col}{ni_yoy_row}'] = f'=IF({prior_col}{ni_row}<=0,"",{col}{ni_row}/{prior_col}{ni_row}-1)'
        ws[f'{col}{ni_yoy_row}'].number_format = pct_fmt

        # Shares Outstanding (hardcoded)
        shares_row = row_map["Shares Outstanding"]
        ws[f'{col}{shares_row}'] = shares
        ws[f'{col}{shares_row}'].number_format = major_fmt

        # Shares % YoY
        shares_yoy_row = row_map["Shares Outstanding_% YoY"]
        if prior_col:
            ws[f'{col}{shares_yoy_row}'] = f'={col}{shares_row}/{prior_col}{shares_row}-1'
        ws[f'{col}{shares_yoy_row}'].number_format = pct_fmt

        # EPS (formula)
        eps_row = row_map["EPS"]
        ws[f'{col}{eps_row}'] = f'={col}{ni_row}/{col}{shares_row}'
        ws[f'{col}{eps_row}'].number_format = eps_fmt

        # EPS % YoY
        eps_yoy_row = row_map["EPS_% YoY"]
        if prior_col:
            ws[f'{col}{eps_yoy_row}'] = f'=IF({prior_col}{eps_row}<=0,"",{col}{eps_row}/{prior_col}{eps_row}-1)'
        ws[f'{col}{eps_yoy_row}'].number_format = pct_fmt

        # EPS Check (hardcoded reported EPS)
        eps_check_row = row_map["EPS Check"]
        ws[f'{col}{eps_check_row}'] = eps_check
        ws[f'{col}{eps_check_row}'].number_format = eps_fmt

    elif is_projection:
        prior_col = get_prior_year_col(year)

        # Projection assumptions (hardcoded, blue/yellow)
        # Revenue % YoY - assume gradually declining growth from ~25% to 15%
        growth_rates = {2025: 0.22, 2026: 0.20, 2027: 0.18, 2028: 0.16, 2029: 0.15, 2030: 0.14}
        rev_yoy_row = row_map["Revenue_% YoY"]
        ws[f'{col}{rev_yoy_row}'] = growth_rates.get(year, 0.15)
        ws[f'{col}{rev_yoy_row}'].number_format = pct_fmt
        ws[f'{col}{rev_yoy_row}'].font = blue_font
        ws[f'{col}{rev_yoy_row}'].fill = yellow_fill

        # Revenue (formula based on % YoY)
        rev_row = row_map["Revenue"]
        ws[f'{col}{rev_row}'] = f'={prior_col}{rev_row}*(1+{col}{rev_yoy_row})'
        ws[f'{col}{rev_row}'].number_format = major_fmt

        # Gross Profit % Margin - assume stable around 46%
        gp_margin_row = row_map["Gross Profit_% Margin"]
        ws[f'{col}{gp_margin_row}'] = 0.46
        ws[f'{col}{gp_margin_row}'].number_format = pct_fmt
        ws[f'{col}{gp_margin_row}'].font = blue_font
        ws[f'{col}{gp_margin_row}'].fill = yellow_fill

        # Gross Profit (formula)
        gp_row = row_map["Gross Profit"]
        ws[f'{col}{gp_row}'] = f'={col}{rev_row}*{col}{gp_margin_row}'
        ws[f'{col}{gp_row}'].number_format = major_fmt

        # Gross Profit % YoY (formula)
        gp_yoy_row = row_map["Gross Profit_% YoY"]
        ws[f'{col}{gp_yoy_row}'] = f'={col}{gp_row}/{prior_col}{gp_row}-1'
        ws[f'{col}{gp_yoy_row}'].number_format = pct_fmt

        # Operating Expenses % YoY - assume growth moderates
        opex_growth = {2025: 0.18, 2026: 0.16, 2027: 0.14, 2028: 0.13, 2029: 0.12, 2030: 0.11}
        opex_yoy_row = row_map["Operating Expenses_% YoY"]
        ws[f'{col}{opex_yoy_row}'] = opex_growth.get(year, 0.12)
        ws[f'{col}{opex_yoy_row}'].number_format = pct_fmt
        ws[f'{col}{opex_yoy_row}'].font = blue_font
        ws[f'{col}{opex_yoy_row}'].fill = yellow_fill

        # Operating Expenses (formula)
        opex_row = row_map["Operating Expenses"]
        ws[f'{col}{opex_row}'] = f'={prior_col}{opex_row}*(1+{col}{opex_yoy_row})'
        ws[f'{col}{opex_row}'].number_format = major_fmt

        # OpEx % Revenue (formula)
        opex_rev_row = row_map["Operating Expenses_% Revenue"]
        ws[f'{col}{opex_rev_row}'] = f'={col}{opex_row}/{col}{rev_row}'
        ws[f'{col}{opex_rev_row}'].number_format = pct_fmt

        # Individual OpEx lines - allocate based on historical mix
        # Product Dev ~28%, Sales & Marketing ~54%, G&A ~18%
        pd_row = row_map["Product Development"]
        ws[f'{col}{pd_row}'] = f'={col}{opex_row}*0.28'
        ws[f'{col}{pd_row}'].number_format = major_fmt

        sm_row = row_map["Sales & Marketing"]
        ws[f'{col}{sm_row}'] = f'={col}{opex_row}*0.54'
        ws[f'{col}{sm_row}'].number_format = major_fmt

        ga_row = row_map["General & Administrative"]
        ws[f'{col}{ga_row}'] = f'={col}{opex_row}*0.18'
        ws[f'{col}{ga_row}'].number_format = major_fmt

        # Total Operating Expenses (sum)
        tot_opex_row = row_map["Total Operating Expenses"]
        ws[f'{col}{tot_opex_row}'] = f'={col}{pd_row}+{col}{sm_row}+{col}{ga_row}'
        ws[f'{col}{tot_opex_row}'].number_format = major_fmt

        # Total OpEx % YoY
        tot_opex_yoy_row = row_map["Total Operating Expenses_% YoY"]
        ws[f'{col}{tot_opex_yoy_row}'] = f'={col}{tot_opex_row}/{prior_col}{tot_opex_row}-1'
        ws[f'{col}{tot_opex_yoy_row}'].number_format = pct_fmt

        # Total OpEx % Revenue
        tot_opex_rev_row = row_map["Total Operating Expenses_% Revenue"]
        ws[f'{col}{tot_opex_rev_row}'] = f'={col}{tot_opex_row}/{col}{rev_row}'
        ws[f'{col}{tot_opex_rev_row}'].number_format = pct_fmt

        # EBIT (formula)
        ebit_row = row_map["EBIT"]
        ws[f'{col}{ebit_row}'] = f'={col}{gp_row}-{col}{tot_opex_row}'
        ws[f'{col}{ebit_row}'].number_format = major_fmt

        # EBIT % YoY
        ebit_yoy_row = row_map["EBIT_% YoY"]
        ws[f'{col}{ebit_yoy_row}'] = f'=IF({prior_col}{ebit_row}=0,"",{col}{ebit_row}/{prior_col}{ebit_row}-1)'
        ws[f'{col}{ebit_yoy_row}'].number_format = pct_fmt

        # EBIT % Margin
        ebit_margin_row = row_map["EBIT_% Margin"]
        ws[f'{col}{ebit_margin_row}'] = f'={col}{ebit_row}/{col}{rev_row}'
        ws[f'{col}{ebit_margin_row}'].number_format = pct_fmt

        # Other Income/Expense - hardcode to 0 in projection
        other_row = row_map["Other Income/Expense"]
        ws[f'{col}{other_row}'] = 0
        ws[f'{col}{other_row}'].number_format = major_fmt

        # Pre-Tax Income (formula = EBIT - Other)
        pretax_row = row_map["Pre-Tax Income"]
        ws[f'{col}{pretax_row}'] = f'={col}{ebit_row}-{col}{other_row}'
        ws[f'{col}{pretax_row}'].number_format = major_fmt

        # Pre-Tax % YoY
        pretax_yoy_row = row_map["Pre-Tax Income_% YoY"]
        ws[f'{col}{pretax_yoy_row}'] = f'=IF({prior_col}{pretax_row}<=0,"",{col}{pretax_row}/{prior_col}{pretax_row}-1)'
        ws[f'{col}{pretax_yoy_row}'].number_format = pct_fmt

        # Taxes % Rate - assume 26% effective rate
        taxes_rate_row = row_map["Taxes_% Rate"]
        ws[f'{col}{taxes_rate_row}'] = 0.26
        ws[f'{col}{taxes_rate_row}'].number_format = pct_fmt
        ws[f'{col}{taxes_rate_row}'].font = blue_font
        ws[f'{col}{taxes_rate_row}'].fill = yellow_fill

        # Taxes (formula)
        taxes_row = row_map["Taxes"]
        ws[f'{col}{taxes_row}'] = f'={col}{pretax_row}*{col}{taxes_rate_row}'
        ws[f'{col}{taxes_row}'].number_format = major_fmt

        # Net Income (formula)
        ni_row = row_map["Net Income"]
        ws[f'{col}{ni_row}'] = f'={col}{pretax_row}-{col}{taxes_row}'
        ws[f'{col}{ni_row}'].number_format = major_fmt

        # Net Income % YoY
        ni_yoy_row = row_map["Net Income_% YoY"]
        ws[f'{col}{ni_yoy_row}'] = f'=IF({prior_col}{ni_row}<=0,"",{col}{ni_row}/{prior_col}{ni_row}-1)'
        ws[f'{col}{ni_yoy_row}'].number_format = pct_fmt

        # Shares Outstanding % YoY - assume flat/slight dilution
        shares_yoy_row = row_map["Shares Outstanding_% YoY"]
        ws[f'{col}{shares_yoy_row}'] = 0.005  # 0.5% dilution
        ws[f'{col}{shares_yoy_row}'].number_format = pct_fmt
        ws[f'{col}{shares_yoy_row}'].font = blue_font
        ws[f'{col}{shares_yoy_row}'].fill = yellow_fill

        # Shares Outstanding (formula)
        shares_row = row_map["Shares Outstanding"]
        ws[f'{col}{shares_row}'] = f'={prior_col}{shares_row}*(1+{col}{shares_yoy_row})'
        ws[f'{col}{shares_row}'].number_format = major_fmt

        # EPS (formula)
        eps_row = row_map["EPS"]
        ws[f'{col}{eps_row}'] = f'={col}{ni_row}/{col}{shares_row}'
        ws[f'{col}{eps_row}'].number_format = eps_fmt

        # EPS % YoY
        eps_yoy_row = row_map["EPS_% YoY"]
        ws[f'{col}{eps_yoy_row}'] = f'=IF({prior_col}{eps_row}<=0,"",{col}{eps_row}/{prior_col}{eps_row}-1)'
        ws[f'{col}{eps_yoy_row}'].number_format = pct_fmt

        # EPS Check - leave blank for projection
        eps_check_row = row_map["EPS Check"]
        ws[f'{col}{eps_check_row}'] = ""

# ============================================================================
# POPULATE QUARTERLY DATA
# ============================================================================

last_actual_qtr = "Q4 '24"

def get_prior_year_qtr_col(qtr):
    """Get column for same quarter prior year"""
    q_num = qtr[1]
    yr = int(qtr[4:6])
    prior_yr = yr - 1
    prior_qtr = f"Q{q_num} '{prior_yr:02d}"
    return quarter_cols.get(prior_qtr)

def get_prior_qtr_col(qtr):
    """Get column for prior quarter (same year or prior year Q4)"""
    q_num = int(qtr[1])
    yr = int(qtr[4:6])
    if q_num > 1:
        prior_qtr = f"Q{q_num-1} '{yr:02d}"
    else:
        prior_qtr = f"Q4 '{yr-1:02d}"
    return quarter_cols.get(prior_qtr)

# Map quarters to actuals
actual_quarters = ["Q1 '23", "Q2 '23", "Q3 '23", "Q4 '23", "Q1 '24", "Q2 '24", "Q3 '24", "Q4 '24"]

for qtr in quarters:
    col = quarter_cols[qtr]
    is_actual = qtr in actual_quarters

    if is_actual and qtr in quarterly_data:
        data = quarterly_data[qtr]
        revenue, gp, prod_dev, sales_mktg, ga, total_opex, _, _, pretax, _, net_inc, shares, eps_check = data

        prior_yr_col = get_prior_year_qtr_col(qtr)

        # Revenue
        rev_row = row_map["Revenue"]
        ws[f'{col}{rev_row}'] = revenue
        ws[f'{col}{rev_row}'].number_format = major_fmt

        # Revenue % YoY
        yoy_row = row_map["Revenue_% YoY"]
        if prior_yr_col:
            ws[f'{col}{yoy_row}'] = f'={col}{rev_row}/{prior_yr_col}{rev_row}-1'
        ws[f'{col}{yoy_row}'].number_format = pct_fmt

        # Gross Profit
        gp_row = row_map["Gross Profit"]
        ws[f'{col}{gp_row}'] = gp
        ws[f'{col}{gp_row}'].number_format = major_fmt

        # GP % YoY
        gp_yoy_row = row_map["Gross Profit_% YoY"]
        if prior_yr_col:
            ws[f'{col}{gp_yoy_row}'] = f'={col}{gp_row}/{prior_yr_col}{gp_row}-1'
        ws[f'{col}{gp_yoy_row}'].number_format = pct_fmt

        # GP % Margin
        gp_margin_row = row_map["Gross Profit_% Margin"]
        ws[f'{col}{gp_margin_row}'] = f'={col}{gp_row}/{col}{rev_row}'
        ws[f'{col}{gp_margin_row}'].number_format = pct_fmt

        # Operating Expenses
        opex_row = row_map["Operating Expenses"]
        ws[f'{col}{opex_row}'] = total_opex
        ws[f'{col}{opex_row}'].number_format = major_fmt

        # OpEx % YoY
        opex_yoy_row = row_map["Operating Expenses_% YoY"]
        if prior_yr_col:
            ws[f'{col}{opex_yoy_row}'] = f'={col}{opex_row}/{prior_yr_col}{opex_row}-1'
        ws[f'{col}{opex_yoy_row}'].number_format = pct_fmt

        # OpEx % Revenue
        opex_rev_row = row_map["Operating Expenses_% Revenue"]
        ws[f'{col}{opex_rev_row}'] = f'={col}{opex_row}/{col}{rev_row}'
        ws[f'{col}{opex_rev_row}'].number_format = pct_fmt

        # Individual OpEx
        pd_row = row_map["Product Development"]
        ws[f'{col}{pd_row}'] = prod_dev
        ws[f'{col}{pd_row}'].number_format = major_fmt

        sm_row = row_map["Sales & Marketing"]
        ws[f'{col}{sm_row}'] = sales_mktg
        ws[f'{col}{sm_row}'].number_format = major_fmt

        ga_row = row_map["General & Administrative"]
        ws[f'{col}{ga_row}'] = ga
        ws[f'{col}{ga_row}'].number_format = major_fmt

        # Total OpEx
        tot_opex_row = row_map["Total Operating Expenses"]
        ws[f'{col}{tot_opex_row}'] = f'={col}{pd_row}+{col}{sm_row}+{col}{ga_row}'
        ws[f'{col}{tot_opex_row}'].number_format = major_fmt

        # Total OpEx % YoY
        tot_opex_yoy_row = row_map["Total Operating Expenses_% YoY"]
        if prior_yr_col:
            ws[f'{col}{tot_opex_yoy_row}'] = f'={col}{tot_opex_row}/{prior_yr_col}{tot_opex_row}-1'
        ws[f'{col}{tot_opex_yoy_row}'].number_format = pct_fmt

        # Total OpEx % Revenue
        tot_opex_rev_row = row_map["Total Operating Expenses_% Revenue"]
        ws[f'{col}{tot_opex_rev_row}'] = f'={col}{tot_opex_row}/{col}{rev_row}'
        ws[f'{col}{tot_opex_rev_row}'].number_format = pct_fmt

        # EBIT
        ebit_row = row_map["EBIT"]
        ws[f'{col}{ebit_row}'] = f'={col}{gp_row}-{col}{tot_opex_row}'
        ws[f'{col}{ebit_row}'].number_format = major_fmt

        # EBIT % YoY
        ebit_yoy_row = row_map["EBIT_% YoY"]
        if prior_yr_col:
            ws[f'{col}{ebit_yoy_row}'] = f'=IF({prior_yr_col}{ebit_row}=0,"",{col}{ebit_row}/{prior_yr_col}{ebit_row}-1)'
        ws[f'{col}{ebit_yoy_row}'].number_format = pct_fmt

        # EBIT % Margin
        ebit_margin_row = row_map["EBIT_% Margin"]
        ws[f'{col}{ebit_margin_row}'] = f'={col}{ebit_row}/{col}{rev_row}'
        ws[f'{col}{ebit_margin_row}'].number_format = pct_fmt

        # Pre-Tax Income
        pretax_row = row_map["Pre-Tax Income"]
        ws[f'{col}{pretax_row}'] = pretax
        ws[f'{col}{pretax_row}'].number_format = major_fmt

        # Other Income/Expense
        other_row = row_map["Other Income/Expense"]
        ws[f'{col}{other_row}'] = f'={col}{ebit_row}-{col}{pretax_row}'
        ws[f'{col}{other_row}'].number_format = major_fmt

        # Pre-Tax % YoY
        pretax_yoy_row = row_map["Pre-Tax Income_% YoY"]
        if prior_yr_col:
            ws[f'{col}{pretax_yoy_row}'] = f'=IF({prior_yr_col}{pretax_row}<=0,"",{col}{pretax_row}/{prior_yr_col}{pretax_row}-1)'
        ws[f'{col}{pretax_yoy_row}'].number_format = pct_fmt

        # Net Income
        ni_row = row_map["Net Income"]
        ws[f'{col}{ni_row}'] = net_inc
        ws[f'{col}{ni_row}'].number_format = major_fmt

        # Taxes
        taxes_row = row_map["Taxes"]
        ws[f'{col}{taxes_row}'] = f'={col}{pretax_row}-{col}{ni_row}'
        ws[f'{col}{taxes_row}'].number_format = major_fmt

        # Taxes % Rate
        taxes_rate_row = row_map["Taxes_% Rate"]
        ws[f'{col}{taxes_rate_row}'] = f'=IF({col}{pretax_row}=0,"",{col}{taxes_row}/{col}{pretax_row})'
        ws[f'{col}{taxes_rate_row}'].number_format = pct_fmt

        # Net Income % YoY
        ni_yoy_row = row_map["Net Income_% YoY"]
        if prior_yr_col:
            ws[f'{col}{ni_yoy_row}'] = f'=IF({prior_yr_col}{ni_row}<=0,"",{col}{ni_row}/{prior_yr_col}{ni_row}-1)'
        ws[f'{col}{ni_yoy_row}'].number_format = pct_fmt

        # Shares
        shares_row = row_map["Shares Outstanding"]
        ws[f'{col}{shares_row}'] = shares
        ws[f'{col}{shares_row}'].number_format = major_fmt

        # Shares % YoY
        shares_yoy_row = row_map["Shares Outstanding_% YoY"]
        if prior_yr_col:
            ws[f'{col}{shares_yoy_row}'] = f'={col}{shares_row}/{prior_yr_col}{shares_row}-1'
        ws[f'{col}{shares_yoy_row}'].number_format = pct_fmt

        # EPS
        eps_row = row_map["EPS"]
        ws[f'{col}{eps_row}'] = f'={col}{ni_row}/{col}{shares_row}'
        ws[f'{col}{eps_row}'].number_format = eps_fmt

        # EPS % YoY
        eps_yoy_row = row_map["EPS_% YoY"]
        if prior_yr_col:
            ws[f'{col}{eps_yoy_row}'] = f'=IF({prior_yr_col}{eps_row}<=0,"",{col}{eps_row}/{prior_yr_col}{eps_row}-1)'
        ws[f'{col}{eps_yoy_row}'].number_format = pct_fmt

        # EPS Check
        eps_check_row = row_map["EPS Check"]
        ws[f'{col}{eps_check_row}'] = eps_check
        ws[f'{col}{eps_check_row}'].number_format = eps_fmt

    else:  # Projection quarter
        prior_yr_col = get_prior_year_qtr_col(qtr)

        if not prior_yr_col:
            continue  # Skip if no prior year data

        # Revenue % YoY (hardcoded assumption)
        rev_yoy_row = row_map["Revenue_% YoY"]
        yr = int(qtr[4:6]) + 2000
        qtr_growth = {2025: 0.20, 2026: 0.18}
        ws[f'{col}{rev_yoy_row}'] = qtr_growth.get(yr, 0.18)
        ws[f'{col}{rev_yoy_row}'].number_format = pct_fmt
        ws[f'{col}{rev_yoy_row}'].font = blue_font
        ws[f'{col}{rev_yoy_row}'].fill = yellow_fill

        # Revenue
        rev_row = row_map["Revenue"]
        ws[f'{col}{rev_row}'] = f'={prior_yr_col}{rev_row}*(1+{col}{rev_yoy_row})'
        ws[f'{col}{rev_row}'].number_format = major_fmt

        # GP % Margin (hardcoded)
        gp_margin_row = row_map["Gross Profit_% Margin"]
        ws[f'{col}{gp_margin_row}'] = 0.46
        ws[f'{col}{gp_margin_row}'].number_format = pct_fmt
        ws[f'{col}{gp_margin_row}'].font = blue_font
        ws[f'{col}{gp_margin_row}'].fill = yellow_fill

        # Gross Profit
        gp_row = row_map["Gross Profit"]
        ws[f'{col}{gp_row}'] = f'={col}{rev_row}*{col}{gp_margin_row}'
        ws[f'{col}{gp_row}'].number_format = major_fmt

        # GP % YoY
        gp_yoy_row = row_map["Gross Profit_% YoY"]
        ws[f'{col}{gp_yoy_row}'] = f'={col}{gp_row}/{prior_yr_col}{gp_row}-1'
        ws[f'{col}{gp_yoy_row}'].number_format = pct_fmt

        # OpEx % YoY (hardcoded)
        opex_yoy_row = row_map["Operating Expenses_% YoY"]
        opex_g = {2025: 0.16, 2026: 0.14}
        ws[f'{col}{opex_yoy_row}'] = opex_g.get(yr, 0.14)
        ws[f'{col}{opex_yoy_row}'].number_format = pct_fmt
        ws[f'{col}{opex_yoy_row}'].font = blue_font
        ws[f'{col}{opex_yoy_row}'].fill = yellow_fill

        # Operating Expenses
        opex_row = row_map["Operating Expenses"]
        ws[f'{col}{opex_row}'] = f'={prior_yr_col}{opex_row}*(1+{col}{opex_yoy_row})'
        ws[f'{col}{opex_row}'].number_format = major_fmt

        # OpEx % Revenue
        opex_rev_row = row_map["Operating Expenses_% Revenue"]
        ws[f'{col}{opex_rev_row}'] = f'={col}{opex_row}/{col}{rev_row}'
        ws[f'{col}{opex_rev_row}'].number_format = pct_fmt

        # Individual OpEx (allocated)
        pd_row = row_map["Product Development"]
        ws[f'{col}{pd_row}'] = f'={col}{opex_row}*0.28'
        ws[f'{col}{pd_row}'].number_format = major_fmt

        sm_row = row_map["Sales & Marketing"]
        ws[f'{col}{sm_row}'] = f'={col}{opex_row}*0.54'
        ws[f'{col}{sm_row}'].number_format = major_fmt

        ga_row = row_map["General & Administrative"]
        ws[f'{col}{ga_row}'] = f'={col}{opex_row}*0.18'
        ws[f'{col}{ga_row}'].number_format = major_fmt

        # Total OpEx
        tot_opex_row = row_map["Total Operating Expenses"]
        ws[f'{col}{tot_opex_row}'] = f'={col}{pd_row}+{col}{sm_row}+{col}{ga_row}'
        ws[f'{col}{tot_opex_row}'].number_format = major_fmt

        # Total OpEx % YoY
        tot_opex_yoy_row = row_map["Total Operating Expenses_% YoY"]
        ws[f'{col}{tot_opex_yoy_row}'] = f'={col}{tot_opex_row}/{prior_yr_col}{tot_opex_row}-1'
        ws[f'{col}{tot_opex_yoy_row}'].number_format = pct_fmt

        # Total OpEx % Revenue
        tot_opex_rev_row = row_map["Total Operating Expenses_% Revenue"]
        ws[f'{col}{tot_opex_rev_row}'] = f'={col}{tot_opex_row}/{col}{rev_row}'
        ws[f'{col}{tot_opex_rev_row}'].number_format = pct_fmt

        # EBIT
        ebit_row = row_map["EBIT"]
        ws[f'{col}{ebit_row}'] = f'={col}{gp_row}-{col}{tot_opex_row}'
        ws[f'{col}{ebit_row}'].number_format = major_fmt

        # EBIT % YoY
        ebit_yoy_row = row_map["EBIT_% YoY"]
        ws[f'{col}{ebit_yoy_row}'] = f'=IF({prior_yr_col}{ebit_row}=0,"",{col}{ebit_row}/{prior_yr_col}{ebit_row}-1)'
        ws[f'{col}{ebit_yoy_row}'].number_format = pct_fmt

        # EBIT % Margin
        ebit_margin_row = row_map["EBIT_% Margin"]
        ws[f'{col}{ebit_margin_row}'] = f'={col}{ebit_row}/{col}{rev_row}'
        ws[f'{col}{ebit_margin_row}'].number_format = pct_fmt

        # Other Income/Expense
        other_row = row_map["Other Income/Expense"]
        ws[f'{col}{other_row}'] = 0
        ws[f'{col}{other_row}'].number_format = major_fmt

        # Pre-Tax Income
        pretax_row = row_map["Pre-Tax Income"]
        ws[f'{col}{pretax_row}'] = f'={col}{ebit_row}-{col}{other_row}'
        ws[f'{col}{pretax_row}'].number_format = major_fmt

        # Pre-Tax % YoY
        pretax_yoy_row = row_map["Pre-Tax Income_% YoY"]
        ws[f'{col}{pretax_yoy_row}'] = f'=IF({prior_yr_col}{pretax_row}<=0,"",{col}{pretax_row}/{prior_yr_col}{pretax_row}-1)'
        ws[f'{col}{pretax_yoy_row}'].number_format = pct_fmt

        # Taxes % Rate (hardcoded)
        taxes_rate_row = row_map["Taxes_% Rate"]
        ws[f'{col}{taxes_rate_row}'] = 0.26
        ws[f'{col}{taxes_rate_row}'].number_format = pct_fmt
        ws[f'{col}{taxes_rate_row}'].font = blue_font
        ws[f'{col}{taxes_rate_row}'].fill = yellow_fill

        # Taxes
        taxes_row = row_map["Taxes"]
        ws[f'{col}{taxes_row}'] = f'={col}{pretax_row}*{col}{taxes_rate_row}'
        ws[f'{col}{taxes_row}'].number_format = major_fmt

        # Net Income
        ni_row = row_map["Net Income"]
        ws[f'{col}{ni_row}'] = f'={col}{pretax_row}-{col}{taxes_row}'
        ws[f'{col}{ni_row}'].number_format = major_fmt

        # Net Income % YoY
        ni_yoy_row = row_map["Net Income_% YoY"]
        ws[f'{col}{ni_yoy_row}'] = f'=IF({prior_yr_col}{ni_row}<=0,"",{col}{ni_row}/{prior_yr_col}{ni_row}-1)'
        ws[f'{col}{ni_yoy_row}'].number_format = pct_fmt

        # Shares % YoY (hardcoded)
        shares_yoy_row = row_map["Shares Outstanding_% YoY"]
        ws[f'{col}{shares_yoy_row}'] = 0.005
        ws[f'{col}{shares_yoy_row}'].number_format = pct_fmt
        ws[f'{col}{shares_yoy_row}'].font = blue_font
        ws[f'{col}{shares_yoy_row}'].fill = yellow_fill

        # Shares
        shares_row = row_map["Shares Outstanding"]
        ws[f'{col}{shares_row}'] = f'={prior_yr_col}{shares_row}*(1+{col}{shares_yoy_row})'
        ws[f'{col}{shares_row}'].number_format = major_fmt

        # EPS
        eps_row = row_map["EPS"]
        ws[f'{col}{eps_row}'] = f'={col}{ni_row}/{col}{shares_row}'
        ws[f'{col}{eps_row}'].number_format = eps_fmt

        # EPS % YoY
        eps_yoy_row = row_map["EPS_% YoY"]
        ws[f'{col}{eps_yoy_row}'] = f'=IF({prior_yr_col}{eps_row}<=0,"",{col}{eps_row}/{prior_yr_col}{eps_row}-1)'
        ws[f'{col}{eps_yoy_row}'].number_format = pct_fmt

        # EPS Check (blank for projection)
        eps_check_row = row_map["EPS Check"]
        ws[f'{col}{eps_check_row}'] = ""

# ============================================================================
# FREEZE PANES
# ============================================================================
ws.freeze_panes = 'D3'

# ============================================================================
# SAVE WORKBOOK
# ============================================================================
output_path = "/home/user/anthropic-claude-code/MELI_Forecast_Model.xlsx"
wb.save(output_path)
print(f"Model saved to: {output_path}")
