# Superstore Sales Data Analysis (Python & Excel)

End-to-end exploratory sales analysis of the public **Sample Superstore** retail dataset (2015–2018), built with **Python (`pandas`, `matplotlib`, `seaborn`, `openpyxl`)** and exported to a formatted, formula-driven **Excel workbook** (`outputs/sales_analysis_summary.xlsx`).

- **Dataset:** Public Kaggle / Tableau *Sample Superstore* (`Orders` + `People` + `Returns` tables)
  - Kaggle references: [Superstore Dataset](https://www.kaggle.com/datasets/vivek468/superstore-dataset-final) / [Sample Superstore Dataset](https://www.kaggle.com/datasets/kyanyj/sample-superstore-dataset)
  - Raw copy downloaded from: `https://raw.githubusercontent.com/leonism/sample-superstore/master/data/superstore.csv` (includes 9,994 order rows, 4 regional managers, and 800 return rows spanning **2015-01-03 to 2018-12-30**).
- **Outputs:**
  - `charts/` — 5 publication-ready PNG charts
  - `outputs/sales_analysis_summary.xlsx` — 5-sheet Excel workbook with dynamic formulas (`SUM`, margins, shares, YoY growth), conditional formatting, and native Excel charts
  - `outputs/key_metrics.json` — machine-readable KPIs backing every figure below

---

## Key Snapshot (2015–2018)

| Metric | Value |
| --- | ---: |
| **Total Sales** | $2,297,200.86 |
| **Total Profit** | $286,397.02 |
| **Overall Profit Margin** | 12.47% |
| **Unique Orders** | 5,009 |
| **Unique Customers** | 793 |
| **Total Units Sold** | 37,873 |
| **Average Order Value** | $458.61 |
| **Avg Ship Lead Time** | 3.96 days |
| **Returned Orders** | 296 orders (5.91% of orders / 8.00% of line items; $180,504.28 in sales) |

---

## Three Business Questions & Answers

### 1. Which product categories and sub-categories drive profit — and which ones lose money?

**Answer:** **Technology** and **Office Supplies** generate **93.6%** of total profit, while **Furniture** contributes only **6.4%** of profit despite driving nearly a third of revenue. Only **3 of 17 sub-categories** are net loss-makers: **Tables (-$17,725)**, **Bookcases (-$3,473)**, and **Supplies (-$1,189)**.

| Category | Sales | Sales Share | Profit | Profit Share | Profit Margin |
| --- | ---: | ---: | ---: | ---: | ---: |
| **Technology** | $836,154.03 | 36.4% | $145,454.95 | 50.8% | 17.4% |
| **Office Supplies** | $719,047.03 | 31.3% | $122,490.80 | 42.8% | 17.0% |
| **Furniture** | $741,999.80 | 32.3% | $18,451.27 | 6.4% | 2.5% |

- **Top profit engines:** **Copiers** ($55,618 profit on just 68 line items, 37.2% margin), **Phones** ($44,516, 13.5% margin), and **Accessories** ($41,937, 25.1% margin).
- **Biggest profit leaks:** **Tables** (-$17,725, -8.6% margin, 26% avg discount), **Bookcases** (-$3,473, -3.0% margin, 21% avg discount), and **Supplies** (-$1,189, -2.6% margin).
- Notably, **Tables are profitable when undiscounted** (+$13,276 at 0% discount across 72 rows), showing the loss is largely driven by discounting rather than demand.

![Category Revenue vs Profit Share and Sub-Category Profit](charts/01_category_subcategory_profit.png)

---

### 2. At what discount threshold do orders stop being profitable?

**Answer:** **20% discount is the profit cliff.** Every single discount level **above 20%** (30% through 80%) is net negative in total profit, and line-item discount correlates strongly and negatively with profit margin (`Pearson r = -0.8645`).

| Discount Tier | Line Items | Row Share | Sales Share | Total Profit | Margin | Loss-Making Rows |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| **0% (No Discount)** | 4,798 | 48.0% | 47.4% | +$320,987.60 | +29.5% | 0.0% |
| **1%–20%** | 3,803 | 38.1% | 36.9% | +$100,785.47 | +11.9% | 13.8% |
| **21%–40%** | 460 | 4.6% | 10.2% | -$35,817.47 | -15.3% | 90.2% |
| **41%–80%** | 933 | 9.3% | 5.6% | -$99,558.59 | -77.4% | **100.0%** |

- Line items with **Discount > 20%** represent only **13.9%** of rows (1,393 of 9,994) and **15.8%** of sales, yet generate **88.7% of all negative-profit dollars** (-$138,515 of -$156,131) and **72.1%** of all loss-making rows (1,348 of 1,871).
- Above **40% discount**, **every single order line item (933 / 933)** lost money.

![Discount Rate vs Profit and Loss Share by Tier](charts/02_discount_vs_profitability.png)

---

### 3. Where and when is growth strongest — and which regions carry margin vs. return risk?

**Answer:** Revenue grew **51.4%** from **$484.2K (2015)** to **$733.2K (2018)** (**14.8% CAGR**; profit up **88.6%** from $49.5K to $93.4K), with **Q4 generating 38.2% of total sales ($878.1K) and 38.6% of profit ($110.6K)**. Regionally, **Central carries the biggest margin risk** (heavy discounting), while **West carries the biggest return risk** (return rate 3×–4× higher than peers).

- **Seasonality:** November alone ($352.5K) generates **5.9×** the revenue of February ($59.8K), alongside a secondary spike in **September** ($307.6K).
- **Regional performance (joined with `People` & `Returns`):**

| Region | Manager | Sales | Profit | Margin | Avg Discount | Line Return Rate |
| --- | --- | ---: | ---: | ---: | ---: | ---: |
| **West** | Anna Andreadi | $725,457.82 | $108,418.45 | 14.9% | 10.9% | **15.3%** |
| **East** | Chuck Magee | $678,781.24 | $91,522.78 | 13.5% | 14.5% | 5.2% |
| **South** | Cassandra Brandow | $391,721.90 | $46,749.43 | 11.9% | 14.7% | 4.3% |
| **Central** | Kelly Williams | $501,239.89 | $39,706.36 | **7.9%** | **24.0%** | 4.0% |

- **State extremes:** 39 of 49 states are profitable, led by **California (+$76,381, 7% avg discount)** and **New York (+$74,039, 6% avg discount)**. The bottom 5 states lose heavily alongside aggressive discounting: **Texas (-$25,729, 37% avg discount)**, **Ohio (-$16,971, 32%)**, **Pennsylvania (-$15,560, 33%)**, **Illinois (-$12,608, 39%)**, and **North Carolina (-$7,491, 28%)**.
- **Return concentration:** West's 15.3% line-item return rate is driven heavily by **California (16.9%)**, **Oregon (16.1%)**, and **Washington (13.0%)** — roughly 3×–4× higher than East, South, and Central.

![Annual Growth and Monthly Sales Seasonality](charts/03_monthly_sales_seasonality.png)

![Regional Margin vs Discount and Return Rate](charts/04_regional_margin_and_returns.png)

![Top 5 Profitable States vs Bottom 5 Loss-Making States](charts/05_state_profit_top_bottom.png)

---

## Recommendations

1. **Cap discretionary discounts at 20%** (especially in Central, Ohio, Pennsylvania, Texas, and Illinois), requiring manager approval for anything higher.
2. **Audit pricing and promo policy on Tables & Bookcases** — Tables remain profitable without discounts, so eliminating deep markdowns turns a -$17.7K loss center positive.
3. **Investigate West Coast returns** (California, Oregon, Washington at 13%–17% return rates) to separate shipping damage, buyer's remorse, or product-specific defects.
4. **Plan inventory & staffing for Q4 (plus September)**, which delivers over half of peak-half demand.

---

## Data Quality & Methodology Notes

- The raw `data/superstore.csv` file bundles three tables stacked sequentially; `src/analyze_sales.py` deterministically splits them into `superstore_orders.csv` (9,994 rows), `superstore_people.csv` (4 rows), and `superstore_returns.csv` (800 rows / 296 unique `Order ID`s).
- **Missing values:** 11 null `Postal Code` entries (zero nulls in revenue, profit, discount, date, category, or region fields).
- **Duplicate check:** 1 exact duplicate line item excluding `Row ID` (`US-2015-150119`, `FUR-CH-10002965`, Sales $281.37, Profit -$12.06). All 9,994 rows are retained for comparability with published Superstore benchmarks.
- **Ship dates:** 0 negative ship lead times (all `Ship Date >= Order Date`).
- **Date range note:** This Tableau-synced export covers **2015–2018** (identical monetary totals to the 2014–2017 Kaggle snapshot, shifted by +1 year).

---

## Project Structure

```text
sales-data-analysis/
├── README.md
├── requirements.txt
├── data/
│   ├── superstore.csv                  # Raw public dataset (Orders + People + Returns)
│   ├── superstore_orders.csv           # Split Orders table (9,994 rows)
│   ├── superstore_people.csv           # Split Regional Managers table (4 rows)
│   └── superstore_returns.csv          # Split Returns table (800 rows)
├── src/
│   └── analyze_sales.py                # Reproducible analysis, charts, and Excel generator
├── charts/
│   ├── 01_category_subcategory_profit.png
│   ├── 02_discount_vs_profitability.png
│   ├── 03_monthly_sales_seasonality.png
│   ├── 04_regional_margin_and_returns.png
│   └── 05_state_profit_top_bottom.png
└── outputs/
    ├── sales_analysis_summary.xlsx     # Multi-sheet formula-driven Excel workbook
    └── key_metrics.json                # Exact KPI snapshot used in this README
```

## How to Run

Using [`uv`](https://docs.astral.sh/uv/) (recommended) or standard `pip`:

```bash
# Option 1: Using uv
uv venv
uv pip install -r requirements.txt
.venv\Scripts\python.exe src\analyze_sales.py

# Option 2: Using pip
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python src/analyze_sales.py
```
