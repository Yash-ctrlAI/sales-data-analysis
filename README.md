# Superstore Sales Analysis

Basic sales analysis of the public Sample Superstore dataset (2015–2018) using Python (`pandas`, `matplotlib`, `seaborn`, `openpyxl`). The script also builds a summary Excel file with formulas and charts.

Dataset: Kaggle [Superstore Dataset](https://www.kaggle.com/datasets/vivek468/superstore-dataset-final) / [Sample Superstore Dataset](https://www.kaggle.com/datasets/kyanyj/sample-superstore-dataset) (downloaded from the CSV copy at `https://raw.githubusercontent.com/leonism/sample-superstore/master/data/superstore.csv`).

It covers 9,994 order rows (5,009 orders, 793 customers) totaling $2,297,200.86 in sales and $286,397.02 in profit (12.47% margin), plus the `People` (4 regional managers) and `Returns` (800 returned line items / 296 orders) tables.

## 3 Questions & Answers

### 1. Which product categories and sub-categories make money, and which ones lose money?

Technology and Office Supplies bring in almost all the profit:

| Category | Sales | Profit | Margin | Share of Profit |
| --- | ---: | ---: | ---: | ---: |
| Technology | $836,154.03 | $145,454.95 | 17.4% | 50.8% |
| Office Supplies | $719,047.03 | $122,490.80 | 17.0% | 42.8% |
| Furniture | $741,999.80 | $18,451.27 | 2.5% | 6.4% |

Furniture has about the same revenue as Office Supplies, but its profit margin is only 2.5%. Out of the 17 sub-categories, only 3 lose money overall:

- Tables: -$17,725 (-8.6% margin, 26% avg discount)
- Bookcases: -$3,473 (-3.0% margin, 21% avg discount)
- Supplies: -$1,189 (-2.6% margin)

The top earners are Copiers ($55,618 on just 68 rows), Phones ($44,516), and Accessories ($41,937). Tables actually made +$13,276 across the 72 rows that had no discount, so heavy discounting is the main problem there.

![Category and sub-category profit](charts/01_category_subcategory_profit.png)

### 2. At what discount do orders stop being profitable?

Above 20%. Discount and profit margin have a strong negative correlation (`r = -0.8645`).

| Discount | Rows | Sales | Profit | Margin | Rows with Loss |
| --- | ---: | ---: | ---: | ---: | ---: |
| 0% | 4,798 | $1,087,908.47 | $320,987.60 | 29.5% | 0.0% |
| 1%–20% | 3,803 | $846,522.24 | $100,785.47 | 11.9% | 13.8% |
| 21%–40% | 460 | $234,137.90 | -$35,817.47 | -15.3% | 90.2% |
| 41%–80% | 933 | $128,632.25 | -$99,558.59 | -77.4% | 100.0% |

Every discount rate above 20% loses money in total. Rows with more than 20% discount are only 13.9% of the dataset (1,393 rows), yet they cause 88.7% of all negative-profit dollars (-$138,515 out of -$156,131). Above 40%, all 933 rows lost money.

![Discount vs profitability](charts/02_discount_vs_profitability.png)

### 3. How did sales change over time, and how do regions compare?

Yearly sales grew 51.4% from 2015 ($484.2K) to 2018 ($733.2K), about 14.8% per year (CAGR). Profit went from $49.5K to $93.4K (+88.6%). Most of the sales happen late in the year: Q4 alone makes up 38.2% of revenue ($878.1K), and November ($352.5K) is nearly 6x February ($59.8K). September also jumps up ($307.6K).

| Region | Manager | Sales | Profit | Margin | Avg Discount | Return Rate |
| --- | --- | ---: | ---: | ---: | ---: | ---: |
| West | Anna Andreadi | $725,457.82 | $108,418.45 | 14.9% | 10.9% | 15.3% |
| East | Chuck Magee | $678,781.24 | $91,522.78 | 13.5% | 14.5% | 5.2% |
| South | Cassandra Brandow | $391,721.90 | $46,749.43 | 11.9% | 14.7% | 4.3% |
| Central | Kelly Williams | $501,239.89 | $39,706.36 | 7.9% | 24.0% | 4.0% |

Two things stand out by region:
- Central has the lowest margin (7.9%) because average discounts there are 24%. Texas (-$25,729, 37% avg discount) and Illinois (-$12,608, 39% avg discount) account for most of those losses.
- West makes the most profit, but its line-item return rate is 15.3% (California 16.9%, Oregon 16.1%, Washington 13.0%), which is 3x to 4x higher than the other regions.

Across all 49 states in the data, 39 are profitable and 10 lose money. The top two are California (+$76,381) and New York (+$74,039). The bottom five are Texas (-$25,729), Ohio (-$16,971), Pennsylvania (-$15,560), Illinois (-$12,608), and North Carolina (-$7,491).

![Annual growth and monthly sales](charts/03_monthly_sales_seasonality.png)

![Regional margin and returns](charts/04_regional_margin_and_returns.png)

![Top and bottom states](charts/05_state_profit_top_bottom.png)

## Notes on the Data

- The downloaded `data/superstore.csv` has the Orders, People, and Returns tables stacked in one file. `src/analyze_sales.py` splits them into `superstore_orders.csv`, `superstore_people.csv`, and `superstore_returns.csv`.
- 11 rows are missing `Postal Code`. Nothing is missing in Sales, Profit, Discount, dates, Category, or Region.
- There is 1 duplicate line item (same order/product/sales/profit, different `Row ID`): `US-2015-150119`, `FUR-CH-10002965`. I kept all 9,994 rows so totals match the standard Superstore dataset.
- All ship dates are on or after the order date (average ship time is 3.96 days).
- This copy covers 2015–2018 (same totals as the older 2014–2017 Kaggle version, shifted forward one year).

## Files

- `src/analyze_sales.py` - splits the data, generates the charts, builds the Excel workbook, and saves metrics to `outputs/key_metrics.json`
- `outputs/sales_analysis_summary.xlsx` - summary sheets with Excel formulas and charts
- `charts/` - the 5 PNG charts used above
- `data/` - raw and split CSV files

## How to Run

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python src/analyze_sales.py
```

If you use `uv`:

```bash
uv venv
uv pip install -r requirements.txt
.venv\Scripts\python.exe src\analyze_sales.py
```
