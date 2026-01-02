# MercadoLibre (MELI) Forecast Model - Owner's Guide

## Overview

This Excel workbook provides a professional-grade income statement forecast model for MercadoLibre, Inc. (NASDAQ: MELI), the leading e-commerce and fintech company in Latin America. The model includes:

- **Historical actuals**: 2015-2024 (annual) and Q1'23-Q4'24 (quarterly)
- **Projections**: 2025-2030 (annual) and Q1'25-Q4'26 (quarterly)

## File Location

- **Workbook**: `MELI_Forecast_Model.xlsx`
- **Generator Script**: `MELI_forecast_model.py`

---

## How to Use the Model

### 1. Understanding the Layout

| Column | Purpose |
|--------|---------|
| A | Narrow navigation/grouping column |
| B | Row labels (line items) |
| C | Text overflow (narrow) |
| D-S | Annual data (2015-2030) |
| T | Divider column |
| U-AJ | Quarterly data (Q1'23-Q4'26) |

### 2. Identifying Actuals vs. Projections

- **Actuals (2015-2024, Q1'23-Q4'24)**: Values derived from SEC filings and earnings reports
- **Projections (2025-2030, Q1'25-Q4'26)**: Formula-driven forecasts based on assumption inputs

### 3. Modifying Projection Assumptions

The five key driver assumptions are highlighted in **blue text on yellow background**:

| Assumption | Location | Description |
|------------|----------|-------------|
| **Revenue % YoY** | Under "Revenue" row | Year-over-year revenue growth rate |
| **Gross Profit % Margin** | Under "Gross Profit" row | Gross margin as % of revenue |
| **Operating Expenses % YoY** | Under "Operating Expenses" row | OpEx growth rate |
| **Taxes % Rate** | Under "Taxes" row | Effective tax rate |
| **Shares Outstanding % YoY** | Under "Shares Outstanding" row | Share dilution rate |

**To change projections:**
1. Navigate to any projection column (2025+ or Q1'25+)
2. Find the yellow-highlighted cells (assumption rows)
3. Enter your new assumption value
4. All downstream calculations (Revenue → EBIT → Net Income → EPS) update automatically

### 4. Tracing Calculations

Every output can be traced to drivers in under 60 seconds:

```
Revenue = Prior Year Revenue × (1 + Revenue % YoY)
Gross Profit = Revenue × Gross Profit % Margin
Operating Expenses = Prior Year OpEx × (1 + OpEx % YoY)
EBIT = Gross Profit - Total Operating Expenses
Pre-Tax Income = EBIT - Other Income/Expense
Taxes = Pre-Tax Income × Tax Rate
Net Income = Pre-Tax Income - Taxes
EPS = Net Income / Shares Outstanding
```

---

## Data Sources

Historical data was compiled from:
- MercadoLibre SEC 10-K and 10-Q filings
- MercadoLibre Investor Relations (investor.mercadolibre.com)
- Quarterly earnings presentations and shareholder letters

---

## Key Modeling Assumptions

### Default Projection Assumptions (2025-2030)

| Year | Revenue Growth | Gross Margin | OpEx Growth | Tax Rate | Share Dilution |
|------|---------------|--------------|-------------|----------|----------------|
| 2025 | 22% | 46% | 18% | 26% | 0.5% |
| 2026 | 20% | 46% | 16% | 26% | 0.5% |
| 2027 | 18% | 46% | 14% | 26% | 0.5% |
| 2028 | 16% | 46% | 13% | 26% | 0.5% |
| 2029 | 15% | 46% | 12% | 26% | 0.5% |
| 2030 | 14% | 46% | 11% | 26% | 0.5% |

**Rationale:**
- Revenue growth gradually decelerates from ~37% (2024) toward ~14% as the business matures
- Gross margin stabilizes at 46%, reflecting recent trends (46.1% in 2024)
- OpEx growth moderates as the company achieves operating leverage
- Tax rate of 26% reflects effective rate based on historical patterns
- Minimal share dilution (~0.5% annually) based on recent trends

### Operating Expense Allocation

Individual OpEx lines are allocated using 3-year historical averages:
- **Product Development**: 28% of total OpEx
- **Sales & Marketing**: 54% of total OpEx
- **General & Administrative**: 18% of total OpEx

### Other Income/Expense

- Hardcoded to **zero** in projection periods
- In actuals, calculated as: EBIT - Pre-Tax Income (captures interest, FX, and other non-operating items)

---

## Interpreting Key Metrics

### EPS Check Row

The "EPS Check" row contains **reported EPS from SEC filings** for comparison:
- Compare "EPS" (calculated) vs. "EPS Check" (reported) to verify model accuracy
- Small differences may arise from rounding or dilution adjustments
- Row is blank in projection periods

### Margin Analysis

Monitor these margin trends for model reasonableness:
- **Gross Profit % Margin**: Should be 45-50% for MELI
- **EBIT % Margin**: Improving trend from ~12% in 2024 toward 15-18% as operating leverage improves
- **Net Income % Margin**: ~9-12% range expected

---

## Scenario Analysis

### Bull Case Example
Increase Revenue % YoY assumptions by 3-5% across projection years:
- This models accelerated growth from Mercado Pago, credit expansion, or new market penetration

### Bear Case Example
Reduce Revenue % YoY by 5% and increase OpEx % YoY by 3%:
- Models slower growth with continued investment spend

### Margin Expansion Scenario
Increase Gross Profit % Margin to 48% and reduce OpEx % YoY by 2%:
- Models operational efficiency improvements

---

## Known Limitations

1. **Currency**: All figures in USD millions (except EPS and shares in millions)
2. **Segment Detail**: Model does not break out Commerce vs. Fintech segments
3. **Balance Sheet/Cash Flow**: Not included (income statement only)
4. **Seasonality**: Quarterly projections use same growth rates per year (no Q4 holiday uplift)
5. **FX Impact**: Not explicitly modeled; historical data reflects reported USD figures

---

## Number Formats Used

| Type | Format | Example |
|------|--------|---------|
| Major lines | `_(* #,##0_);_(* (#,##0);_(* "–"_);_(@_)` | 20,777 |
| EPS | `_(* #,##0.00_);_(* (#,##0.00);_(* "–"_);_(@_)` | 37.69 |
| Percentages | `_(* #,##0%_);_(* (#,##0%);_(* "–"_);_(@_)` | 22% |

---

## Regenerating the Model

To regenerate or modify the model programmatically:

```bash
python3 MELI_forecast_model.py
```

The Python script uses `openpyxl` and can be modified to:
- Update historical data with new quarterly/annual results
- Adjust default projection assumptions
- Add new line items or metrics

---

## Contact & Updates

Model generated: January 2026

For updated financial data, refer to:
- [MercadoLibre Investor Relations](https://investor.mercadolibre.com)
- SEC EDGAR filings for MELI

---

*This model is for educational and analytical purposes. Always verify data against official SEC filings before making investment decisions.*
