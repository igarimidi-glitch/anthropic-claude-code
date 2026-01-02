# META Platforms Forecast Model - Owner's Guide

## Overview

This Excel workbook contains a fully editable financial forecast model for **Meta Platforms, Inc. (NASDAQ: META)**. The model projects the company's Income Statement and per-share metrics from 2015 through 2030, with quarterly granularity from Q1'23 through Q4'26.

## File Location
- **Workbook:** `META_Forecast_Model.xlsx`

---

## Model Structure

### Column Layout

| Section | Columns | Description |
|---------|---------|-------------|
| Labels | A-C | Row labels (Column A narrow, B main labels, C overflow) |
| Annual Data | D-S | Fiscal years 2015-2030 (16 years) |
| Divider | T | Narrow separator column |
| Quarterly Data | U-AJ | Q1'23 through Q4'26 (16 quarters) |

### Row Structure

The Income Statement follows this exact ordering with sub-lines indented below each major line:

1. **Revenue** + % YoY
2. **Gross Profit** + % YoY, % Margin
3. **Operating Expenses** + % YoY, % Revenue
   - Research & Development
   - Marketing & Sales
   - General & Administrative
4. **Total Operating Expenses** + % YoY, % Revenue
5. **EBIT** + % YoY, % Margin
6. **Other Income/Expense**
7. **Pre-Tax Income** + % YoY
8. **Taxes** + % Rate
9. **Net Income** + % YoY
10. **Shares Outstanding** + % YoY
11. **EPS** + % YoY
12. **EPS Check** (reported EPS for validation)

---

## Historical vs. Projection Periods

### Historical (Actuals)
- **Annual:** 2015-2024
- **Quarterly:** Q1'23 - Q4'24

Historical periods contain hardcoded actual values from SEC filings and earnings reports. Sub-line percentages (% YoY, % Margin, etc.) are calculated formulas.

### Projection
- **Annual:** 2025-2030
- **Quarterly:** Q1'25 - Q4'26

Projection periods use formulas driven by the five key assumption sub-lines highlighted in **blue text on yellow background**.

---

## Five Key Editable Assumptions

These cells are highlighted with **blue text** and **yellow fill** and drive all projections:

| Assumption | Location | Default Value | Description |
|------------|----------|---------------|-------------|
| **Revenue % YoY** | Row 6 | 10% | Annual revenue growth rate |
| **Gross Profit % Margin** | Row 10 | 81% | Gross margin as % of revenue |
| **Operating Expenses % YoY** | Row 14 | 8% | Annual OpEx growth rate |
| **Taxes % Rate** | Row 36 | 20% | Effective tax rate |
| **Shares Outstanding % YoY** | Row 43 | -2% | Share count change (negative = buybacks) |

**To run scenarios:** Simply change these highlighted cells and watch the changes flow through to EBIT, Net Income, and EPS.

---

## Formula Logic

### Revenue Projection
```
Revenue_t = Revenue_(t-1) * (1 + Revenue %YoY_t)
```
For quarters: Uses same quarter prior year as base.

### Gross Profit Projection
```
Gross Profit_t = Revenue_t * (Gross Profit %Margin_t)
```

### Operating Expenses Projection
```
OpEx_t = OpEx_(t-1) * (1 + OpEx %YoY_t)
```
Individual expense lines (R&D, Marketing, G&A) are allocated based on 2024 mix:
- R&D: 68%
- Marketing & Sales: 17%
- G&A: 15%

### Total Operating Expenses
```
Total OpEx = R&D + Marketing & Sales + G&A
```

### EBIT
```
EBIT = Gross Profit - Total Operating Expenses
```

### Other Income/Expense
- **Historical:** Calculated as Pre-Tax Income - EBIT
- **Projection:** Hardcoded to $0

### Pre-Tax Income
```
Pre-Tax Income = EBIT + Other Income/Expense
```

### Taxes
```
Taxes = Pre-Tax Income * Tax Rate %
```

### Net Income
```
Net Income = Pre-Tax Income - Taxes
```

### Shares Outstanding
```
Shares_t = Shares_(t-1) * (1 + Shares %YoY_t)
```

### EPS
```
EPS = Net Income / Shares Outstanding
```

---

## Data Sources

Historical financial data was sourced from:
- Meta Platforms SEC 10-K annual filings (2015-2024)
- Quarterly earnings press releases (Q1'23-Q4'24)
- Investor relations disclosures

All figures are in **millions USD** except per-share data.

---

## Number Formats

| Type | Format | Example |
|------|--------|---------|
| Major lines | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` | 164,501 |
| EPS | `_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)` | 23.86 |
| Percentages | `_(* #,##0%_);_(* (#,##0%);_(* "-"_);_(@_)` | 22% |

---

## EPS Validation

The **EPS Check** row contains reported diluted EPS from Meta's earnings releases. Compare this to the calculated EPS row above to validate the model's accuracy. Minor differences may occur due to:
- Rounding
- Non-GAAP adjustments
- Timing differences in share count calculations

---

## Key Modeling Decisions

1. **Operating Expense Allocation:** Projected total OpEx is allocated to R&D (68%), Marketing (17%), and G&A (15%) based on 2024 actuals.

2. **Other Income/Expense:** Set to zero in projections. In historical periods, this captures interest income, investment gains/losses, and other non-operating items.

3. **Tax Rate:** Uses a 20% effective rate based on Meta's historical range of 16-25%.

4. **Share Buybacks:** Assumes 2% annual reduction in diluted shares, consistent with Meta's aggressive buyback program.

---

## How to Use This Model

### Scenario Analysis
1. Open the workbook in Excel
2. Navigate to projection years (2025+)
3. Modify the blue/yellow highlighted assumption cells
4. Observe how changes flow through to Net Income and EPS

### Sensitivity Testing
- **Bull Case:** Increase Revenue % YoY to 15%, Gross Margin to 83%
- **Bear Case:** Reduce Revenue % YoY to 5%, increase OpEx % YoY to 12%
- **Buyback Acceleration:** Change Shares % YoY to -5%

### Tracing Any Output
Every output can be traced back to inputs in under 60 seconds:
1. Click on any cell
2. Use Excel's formula auditing (Formulas > Trace Precedents)
3. Follow the chain back to the highlighted assumption cells

---

## Maintenance Notes

- **Gridlines:** Turned off per specification
- **No VBA/Macros:** Pure Excel formulas only
- **No Circular References:** Model is linear and straightforward
- **Unlocked:** All cells are editable

---

## Contact & Version

- **Model Version:** 1.0
- **Created:** January 2026
- **Data Through:** FY2024 / Q4'24

---

*This model is for educational and analytical purposes. Always verify key assumptions against official SEC filings before making investment decisions.*
