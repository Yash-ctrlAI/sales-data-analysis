"""End-to-end Superstore sales data analysis, visualizations, and Excel report."""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import seaborn as sns

PROJECT_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_DIR / "data"
CHARTS_DIR = PROJECT_DIR / "charts"
OUTPUTS_DIR = PROJECT_DIR / "outputs"
RAW_PATH = DATA_DIR / "superstore.csv"

# Cohesive, colorblind-safe corporate palette
NAVY = "#1B365D"
BLUE = "#2B6CB0"
TEAL = "#0D9488"
SLATE = "#64748B"
AMBER = "#D97706"
CRIMSON = "#C53030"
LIGHT_BG = "#F8FAFC"
GRID_COLOR = "#E2E8F0"
POSITIVE = "#0F766E"
NEGATIVE = "#C53030"


def split_raw_dataset() -> tuple[Path, Path, Path]:
    """Split the bundled Superstore CSV into Orders, People, and Returns tables."""
    lines = RAW_PATH.read_text(encoding="utf-8-sig").splitlines()
    people_idx = next(i for i, line in enumerate(lines) if line.strip() == "Person,Region")
    returns_idx = next(i for i, line in enumerate(lines) if line.strip() == "Returned,Order ID")

    orders_path = DATA_DIR / "superstore_orders.csv"
    people_path = DATA_DIR / "superstore_people.csv"
    returns_path = DATA_DIR / "superstore_returns.csv"

    orders_path.write_text("\n".join(lines[:people_idx]) + "\n", encoding="utf-8")
    people_path.write_text("\n".join(lines[people_idx:returns_idx]) + "\n", encoding="utf-8")
    returns_path.write_text("\n".join(lines[returns_idx:]) + "\n", encoding="utf-8")
    return orders_path, people_path, returns_path


def load_and_prepare() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, dict]:
    """Load split tables, enrich with dates/margins/returns, and capture data quality stats."""
    orders_path, people_path, returns_path = split_raw_dataset()
    orders = pd.read_csv(orders_path)
    people = pd.read_csv(people_path)
    returns = pd.read_csv(returns_path)

    null_counts = {k: int(v) for k, v in orders.isna().sum().items() if v > 0}
    dup_count = int(orders.drop(columns=["Row ID"]).duplicated().sum())

    orders["Order Date"] = pd.to_datetime(orders["Order Date"])
    orders["Ship Date"] = pd.to_datetime(orders["Ship Date"])
    orders["Year"] = orders["Order Date"].dt.year
    orders["Quarter"] = orders["Order Date"].dt.quarter
    orders["Month"] = orders["Order Date"].dt.month
    orders["YearMonth"] = orders["Order Date"].dt.to_period("M").dt.to_timestamp()
    orders["Ship Days"] = (orders["Ship Date"] - orders["Order Date"]).dt.days
    orders["Returned"] = orders["Order ID"].isin(set(returns["Order ID"]))
    orders["Discount Tier"] = pd.cut(
        orders["Discount"],
        bins=[-0.01, 0.0, 0.2, 0.4, 1.0],
        labels=["0% (No Discount)", "1%–20%", "21%–40%", "41%–80%"],
    )
    orders["Profit Margin"] = orders["Profit"] / orders["Sales"]
    orders = orders.merge(people, on="Region", how="left").rename(columns={"Person": "Regional Manager"})

    dq = {
        "rows": int(len(orders)),
        "columns": int(orders.shape[1]),
        "date_min": orders["Order Date"].min().strftime("%Y-%m-%d"),
        "date_max": orders["Order Date"].max().strftime("%Y-%m-%d"),
        "null_counts": null_counts,
        "exact_duplicate_line_items_excl_row_id": dup_count,
        "returns_rows": int(len(returns)),
        "unique_returned_order_ids": int(returns["Order ID"].nunique()),
        "people_rows": int(len(people)),
    }
    return orders, people, returns, dq


def setup_plot_style() -> None:
    sns.set_theme(style="whitegrid")
    plt.rcParams.update(
        {
            "figure.facecolor": "white",
            "axes.facecolor": "white",
            "axes.edgecolor": "#CBD5E1",
            "axes.linewidth": 0.8,
            "grid.color": GRID_COLOR,
            "grid.linestyle": "-",
            "grid.linewidth": 0.7,
            "font.family": "DejaVu Sans",
            "axes.titlesize": 13,
            "axes.titleweight": "bold",
            "axes.labelsize": 10,
            "axes.labelcolor": "#1E293B",
            "xtick.color": "#334155",
            "ytick.color": "#334155",
            "legend.frameon": False,
        }
    )


def plot_category_subcategory(orders: pd.DataFrame) -> None:
    """Chart 1: Category Sales vs. Profit Share + Sub-Category Profit ranking."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 6.2), gridspec_kw={"width_ratios": [1, 1.45]})
    fig.patch.set_facecolor("white")

    cat = (
        orders.groupby("Category", as_index=False)
        .agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
        .sort_values("Profit", ascending=False)
    )
    cat["Sales Share %"] = cat["Sales"] / cat["Sales"].sum() * 100
    cat["Profit Share %"] = cat["Profit"] / cat["Profit"].sum() * 100
    cat["Margin %"] = cat["Profit"] / cat["Sales"] * 100

    x = np.arange(len(cat))
    width = 0.36
    b1 = ax1.bar(x - width / 2, cat["Sales Share %"], width, label="Share of Sales (%)", color=BLUE)
    b2 = ax1.bar(x + width / 2, cat["Profit Share %"], width, label="Share of Profit (%)", color=TEAL)

    for bar in b1:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 1.0, f"{h:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
    for bar, margin in zip(b2, cat["Margin %"]):
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2 + 0.03, h + 1.0, f"{h:.1f}%\n({margin:.1f}%)", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=POSITIVE)

    ax1.set_title("Revenue Share vs. Profit Share by Category", loc="left", pad=14, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(cat["Category"], fontsize=10, fontweight="bold")
    ax1.set_ylabel("Percentage of Total (%)")
    ax1.set_ylim(0, 64)
    ax1.legend(loc="upper right", fontsize=9)
    ax1.xaxis.grid(False)
    sns.despine(ax=ax1)

    sub = orders.groupby("Sub-Category", as_index=False)["Profit"].sum().sort_values("Profit")
    colors = [CRIMSON if p < 0 else TEAL for p in sub["Profit"]]
    bars = ax2.barh(sub["Sub-Category"], sub["Profit"] / 1000, color=colors, height=0.72)
    ax2.axvline(0, color="#334155", linewidth=1.0)

    for bar, val in zip(bars, sub["Profit"]):
        offset = 1.1 if val >= 0 else -1.1
        ha = "left" if val >= 0 else "right"
        lbl = f"${val:,.0f}" if val >= 0 else f"-${abs(val):,.0f}"
        ax2.text(
            val / 1000 + offset,
            bar.get_y() + bar.get_height() / 2,
            lbl,
            va="center",
            ha=ha,
            fontsize=8.3,
            fontweight="bold" if val < 0 or val > 40000 else "normal",
            color=CRIMSON if val < 0 else "#1E293B",
        )

    ax2.set_title("Total Profit by Sub-Category (3 Losing Sub-Categories)", loc="left", pad=14, color=NAVY)
    ax2.set_xlabel("Total Profit ($ Thousands)")
    ax2.set_xlim(-28, 69)
    ax2.xaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v:,.0f}K"))
    ax2.yaxis.grid(False)
    sns.despine(ax=ax2)

    fig.suptitle("Q1: Technology Drives Half of Profit; Furniture Margins Collapse in Tables & Bookcases", fontsize=14.5, fontweight="bold", color=NAVY, y=0.98)
    fig.text(0.5, 0.01, "Source: Sample Superstore (2015–2018, 9,994 order line items). Parentheses in left panel show profit margin (Profit / Sales).", ha="center", fontsize=8.5, color=SLATE)
    plt.tight_layout(rect=[0, 0.03, 1, 0.94])
    fig.savefig(CHARTS_DIR / "01_category_subcategory_profit.png", dpi=200)
    plt.close(fig)


def plot_discount_impact(orders: pd.DataFrame) -> None:
    """Chart 2: Total Profit by Discount Level + Loss-Making Order Share by Tier."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5.8), gridspec_kw={"width_ratios": [1.35, 1]})

    disc = (
        orders.groupby("Discount", as_index=False)
        .agg(
            Rows=("Row ID", "count"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Loss_Rows=("Profit", lambda s: (s < 0).sum()),
        )
        .sort_values("Discount")
    )
    disc["Margin %"] = disc["Profit"] / disc["Sales"] * 100
    labels = [f"{int(round(d * 100))}%" for d in disc["Discount"]]
    colors = [TEAL if d <= 0.2 else CRIMSON for d in disc["Discount"]]

    bars = ax1.bar(labels, disc["Profit"] / 1000, color=colors, width=0.7)
    ax1.axhline(0, color="#334155", linewidth=1.0)
    ax1.axvline(3.5, color=AMBER, linestyle="--", linewidth=1.6)
    ax1.text(3.62, 270, "20% Discount\nProfit Cliff", color=AMBER, fontsize=9, fontweight="bold", va="top")

    for bar, val in zip(bars, disc["Profit"]):
        va = "bottom" if val >= 0 else "top"
        pad = 6 if val >= 0 else -6
        abs_k = abs(val) / 1000
        num_str = f"{abs_k:.0f}K" if abs(val) >= 10000 else f"{abs_k:.1f}K"
        label_txt = f"${num_str}" if val >= 0 else f"-${num_str}"
        ax1.text(
            bar.get_x() + bar.get_width() / 2,
            val / 1000 + pad,
            label_txt,
            ha="center",
            va=va,
            fontsize=8,
            fontweight="bold",
            color=POSITIVE if val >= 0 else CRIMSON,
        )

    ax1.set_title("Total Profit by Exact Discount Rate", loc="left", pad=12, color=NAVY)
    ax1.set_xlabel("Order Line Discount Rate")
    ax1.set_ylabel("Total Profit ($ Thousands)")
    ax1.set_ylim(-68, 365)
    ax1.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v:,.0f}K"))
    ax1.xaxis.grid(False)
    sns.despine(ax=ax1)

    tier = orders.groupby("Discount Tier", observed=False, as_index=False).agg(
        Rows=("Row ID", "count"),
        Sales=("Sales", "sum"),
        Profit=("Profit", "sum"),
        Loss_Rows=("Profit", lambda s: (s < 0).sum()),
    )
    tier["Loss %"] = tier["Loss_Rows"] / tier["Rows"] * 100
    tier["Margin %"] = tier["Profit"] / tier["Sales"] * 100
    t_colors = [TEAL, BLUE, AMBER, CRIMSON]
    tb = ax2.bar(tier["Discount Tier"], tier["Loss %"], color=t_colors, width=0.62)

    for bar, pct, rows, mgn in zip(tb, tier["Loss %"], tier["Rows"], tier["Margin %"]):
        ax2.text(
            bar.get_x() + bar.get_width() / 2,
            pct + 2.2,
            f"{pct:.1f}% loss\n{rows:,} rows\n({mgn:.1f}% mgn)",
            ha="center",
            va="bottom",
            fontsize=7.9,
            fontweight="bold",
            color="#1E293B",
        )

    ax2.set_title("Share of Line Items Losing Money by Tier", loc="left", pad=12, color=NAVY)
    ax2.set_ylabel("% of Order Lines with Profit < $0")
    ax2.set_xlim(-0.58, 3.58)
    ax2.set_ylim(0, 124)
    ax2.xaxis.grid(False)
    sns.despine(ax=ax2)

    fig.suptitle("Q2: Above 20% Discount, Profitability Collapses (88.7% of All Loss Dollars)", fontsize=14.5, fontweight="bold", color=NAVY, y=0.98)
    fig.text(0.5, 0.01, "Source: Sample Superstore (2015–2018). Line-item discount vs. profit margin Pearson r = −0.86.", ha="center", fontsize=8.5, color=SLATE)
    plt.tight_layout(rect=[0, 0.03, 1, 0.94])
    fig.savefig(CHARTS_DIR / "02_discount_vs_profitability.png", dpi=200)
    plt.close(fig)


def plot_growth_seasonality(orders: pd.DataFrame) -> None:
    """Chart 3: Annual growth and monthly seasonality heatmap/bar profile."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5.6), gridspec_kw={"width_ratios": [1, 1.35]})

    yr = orders.groupby("Year", as_index=False).agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    yr["Margin %"] = yr["Profit"] / yr["Sales"] * 100
    x = np.arange(len(yr))
    w = 0.36
    b1 = ax1.bar(x - w / 2, yr["Sales"] / 1000, w, label="Sales ($K)", color=BLUE)
    b2 = ax1.bar(x + w / 2, yr["Profit"] / 1000, w, label="Profit ($K)", color=TEAL)

    for bar in b1:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 14, f"${h:,.0f}K", ha="center", va="bottom", fontsize=8.7, fontweight="bold", color=NAVY)
    for bar, mgn in zip(b2, yr["Margin %"]):
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 14, f"${h:,.0f}K\n({mgn:.1f}%)", ha="center", va="bottom", fontsize=7.8, color=POSITIVE, fontweight="bold")

    ax1.set_title("Annual Sales & Profit Trajectory (2015–2018)", loc="left", pad=12, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr["Year"].astype(str), fontsize=10, fontweight="bold")
    ax1.set_ylabel("$ Thousands")
    ax1.set_ylim(0, 860)
    ax1.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v:,.0f}K"))
    ax1.legend(loc="upper left", fontsize=9)
    ax1.xaxis.grid(False)
    sns.despine(ax=ax1)

    mo = orders.groupby("Month", as_index=False).agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    month_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    colors = [NAVY if m in (10, 11, 12) else (AMBER if m == 9 else "#93C5FD") for m in mo["Month"]]
    bars = ax2.bar(month_names, mo["Sales"] / 1000, color=colors, width=0.72)
    for bar, val in zip(bars, mo["Sales"]):
        if val >= 200000 or val == mo["Sales"].min():
            ax2.text(bar.get_x() + bar.get_width() / 2, val / 1000 + 8, f"${val / 1000:.0f}K", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)

    ax2.set_title("Cumulative Monthly Sales (Q4 Highlighted in Navy)", loc="left", pad=12, color=NAVY)
    ax2.set_ylabel("Total Sales ($ Thousands, 2015–2018)")
    ax2.set_ylim(0, 415)
    ax2.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v:,.0f}K"))
    ax2.xaxis.grid(False)
    ax2.annotate(
        "Q4 = 38.2% of total sales\n($878.1K | $110.6K profit)",
        xy=(10, 352),
        xytext=(4.9, 345),
        arrowprops={"arrowstyle": "->", "color": NAVY, "lw": 1.2},
        fontsize=9,
        fontweight="bold",
        color=NAVY,
        parse_math=False,
        bbox={"boxstyle": "round,pad=0.35", "facecolor": "#EFF6FF", "edgecolor": BLUE, "lw": 0.9},
    )
    sns.despine(ax=ax2)

    fig.suptitle("Q3a: Revenue Grew 51.4% Over 4 Years, With Heavy Q4 Seasonality", fontsize=14.5, fontweight="bold", color=NAVY, y=0.98)
    fig.text(0.5, 0.01, "Source: Sample Superstore (2015–2018). Amber bar marks the September back-to-business spike.", ha="center", fontsize=8.5, color=SLATE)
    plt.tight_layout(rect=[0, 0.03, 1, 0.94])
    fig.savefig(CHARTS_DIR / "03_monthly_sales_seasonality.png", dpi=200)
    plt.close(fig)


def plot_regional_margin_returns(orders: pd.DataFrame) -> None:
    """Chart 4: Regional Profit Margin vs Avg Discount and Return Rate."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.5))

    reg = (
        orders.groupby(["Region", "Regional Manager"], as_index=False)
        .agg(
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
            Return_Rate=("Returned", "mean"),
        )
        .sort_values("Profit", ascending=False)
    )
    reg["Margin %"] = reg["Profit"] / reg["Sales"] * 100
    labels = [f"{r}\n({m.split()[0]})" for r, m in zip(reg["Region"], reg["Regional Manager"])]
    x = np.arange(len(reg))
    w = 0.36

    b1 = ax1.bar(x - w / 2, reg["Margin %"], w, label="Profit Margin (%)", color=TEAL)
    b2 = ax1.bar(x + w / 2, reg["Avg_Discount"] * 100, w, label="Avg Discount (%)", color=AMBER)

    for bar in b1:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.6, f"{h:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color=POSITIVE)
    for bar in b2:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.6, f"{h:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color="#B45309")

    ax1.set_title("Profit Margin vs. Average Discount by Region", loc="left", pad=12, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(labels, fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("Percentage (%)")
    ax1.set_ylim(0, 30)
    ax1.legend(loc="upper left", fontsize=9)
    ax1.xaxis.grid(False)
    sns.despine(ax=ax1)

    colors_ret = [CRIMSON if r >= 0.10 else SLATE for r in reg["Return_Rate"]]
    bars = ax2.bar(labels, reg["Return_Rate"] * 100, color=colors_ret, width=0.56)
    avg_ret = orders["Returned"].mean() * 100
    ax2.axhline(avg_ret, color=NAVY, linestyle="--", linewidth=1.2)
    ax2.text(3.38, avg_ret + 0.4, f"Overall Avg:\n{avg_ret:.1f}%", ha="right", va="bottom", fontsize=8.5, color=NAVY, fontweight="bold")

    for bar, val in zip(bars, reg["Return_Rate"] * 100):
        ax2.text(bar.get_x() + bar.get_width() / 2, val + 0.4, f"{val:.1f}%", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=CRIMSON if val >= 10 else "#334155")

    ax2.set_title("Line-Item Return Rate by Region", loc="left", pad=12, color=NAVY)
    ax2.set_ylabel("Returned Line Items (%)")
    ax2.set_ylim(0, 19)
    ax2.xaxis.grid(False)
    sns.despine(ax=ax2)

    fig.suptitle("Q3b: Central Has the Margin Risk (24.0% Discount); West Has the Return Risk (15.3% Returns)", fontsize=14, fontweight="bold", color=NAVY, y=0.98)
    fig.text(0.5, 0.01, "Source: Sample Superstore Orders joined with People & Returns tables (800 returned line items across 296 orders).", ha="center", fontsize=8.5, color=SLATE)
    plt.tight_layout(rect=[0, 0.03, 1, 0.94])
    fig.savefig(CHARTS_DIR / "04_regional_margin_and_returns.png", dpi=200)
    plt.close(fig)


def plot_state_profit_extremes(orders: pd.DataFrame) -> None:
    """Chart 5: Top 5 most profitable vs. Bottom 5 loss-making states."""
    st = orders.groupby(["State", "Region"], as_index=False).agg(
        Sales=("Sales", "sum"),
        Profit=("Profit", "sum"),
        Avg_Discount=("Discount", "mean"),
    )
    top5 = st.sort_values("Profit", ascending=False).head(5)
    bot5 = st.sort_values("Profit", ascending=True).head(5)
    combo = pd.concat([bot5, top5]).sort_values("Profit")

    fig, ax = plt.subplots(figsize=(11.5, 5.8))
    colors = [CRIMSON if p < 0 else TEAL for p in combo["Profit"]]
    bars = ax.barh(combo["State"] + " (" + combo["Region"] + ")", combo["Profit"] / 1000, color=colors, height=0.68)
    ax.axvline(0, color="#334155", linewidth=1.0)

    for bar, val, disc in zip(bars, combo["Profit"], combo["Avg_Discount"]):
        offset = 1.6 if val >= 0 else -1.6
        ha = "left" if val >= 0 else "right"
        val_str = f"${val:,.0f}" if val >= 0 else f"-${abs(val):,.0f}"
        ax.text(
            val / 1000 + offset,
            bar.get_y() + bar.get_height() / 2,
            f"{val_str}  (avg disc {disc*100:.0f}%)",
            va="center",
            ha=ha,
            fontsize=8.8,
            fontweight="bold",
            color=CRIMSON if val < 0 else "#1E293B",
        )

    ax.set_title("Top 5 Profitable States vs. Bottom 5 Loss-Making States", loc="left", pad=14, color=NAVY, fontsize=14, fontweight="bold")
    ax.set_xlabel("Total Profit ($ Thousands)")
    ax.set_xlim(-66, 118)
    ax.xaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v:,.0f}K"))
    ax.yaxis.grid(False)
    sns.despine(ax=ax)
    fig.text(0.5, 0.01, "Source: Sample Superstore (2015–2018). Loss-making states average 28%–39% discounts vs. 0%–7% in top profit states.", ha="center", fontsize=8.5, color=SLATE)
    plt.tight_layout(rect=[0, 0.03, 1, 0.98])
    fig.savefig(CHARTS_DIR / "05_state_profit_top_bottom.png", dpi=200)
    plt.close(fig)


def build_excel_workbook(orders: pd.DataFrame, people: pd.DataFrame, returns: pd.DataFrame) -> Path:
    """Create a polished, formula-driven Excel workbook summarizing all findings."""
    wb = openpyxl.Workbook()
    header_fill = PatternFill("solid", fgColor="1B365D")
    sub_fill = PatternFill("solid", fgColor="EFF6FF")
    kpi_fill = PatternFill("solid", fgColor="F1F5F9")
    total_fill = PatternFill("solid", fgColor="E2E8F0")
    white_font = Font(color="FFFFFF", bold=True, size=11, name="Calibri")
    title_font = Font(color="1B365D", bold=True, size=15, name="Calibri")
    subtitle_font = Font(color="475569", italic=True, size=10, name="Calibri")
    kpi_label_font = Font(color="475569", bold=True, size=9.5, name="Calibri")
    kpi_val_font = Font(color="1B365D", bold=True, size=14, name="Calibri")
    bold_font = Font(bold=True, size=10, name="Calibri")
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def style_table_header(ws, row_idx: int, col_count: int) -> None:
        for c in range(1, col_count + 1):
            cell = ws.cell(row=row_idx, column=c)
            cell.fill = header_fill
            cell.font = white_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[row_idx].height = 24

    def auto_width(ws, min_w: int = 12, max_w: int = 34) -> None:
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            length = max((len(str(c.value)) if c.value is not None else 0) for c in col)
            ws.column_dimensions[col_letter].width = max(min_w, min(max_w, length + 4))

    # --- Sheet 1: Executive Summary ---
    ws_exec = wb.active
    ws_exec.title = "Executive Summary"
    ws_exec.views.sheetView[0].showGridLines = False
    ws_exec.merge_cells("A1:G1")
    ws_exec["A1"] = "Superstore Sales Data Analysis (2015–2018)"
    ws_exec["A1"].font = title_font
    ws_exec.merge_cells("A2:G2")
    ws_exec["A2"] = "Public Kaggle / Tableau Sample Superstore | 9,994 Order Line Items | 296 Returned Orders"
    ws_exec["A2"].font = subtitle_font

    kpis = [
        ("Total Sales", float(orders["Sales"].sum()), "$#,##0"),
        ("Total Profit", float(orders["Profit"].sum()), "$#,##0"),
        ("Profit Margin", "=B5/A5", "0.00%"),
        ("Unique Orders", int(orders["Order ID"].nunique()), "#,##0"),
        ("Unique Customers", int(orders["Customer ID"].nunique()), "#,##0"),
        ("Line Return Rate", float(orders["Returned"].mean()), "0.0%"),
        ("Avg Order Value", float(orders.groupby("Order ID")["Sales"].sum().mean()), "$#,##0.00"),
    ]
    for i, (lbl, val, fmt) in enumerate(kpis, start=1):
        c_lbl = ws_exec.cell(row=4, column=i, value=lbl)
        c_val = ws_exec.cell(row=5, column=i, value=val)
        c_lbl.font = kpi_label_font
        c_lbl.fill = kpi_fill
        c_lbl.alignment = Alignment(horizontal="center")
        c_lbl.border = border
        c_val.font = kpi_val_font
        c_val.fill = sub_fill
        c_val.number_format = fmt
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.border = border
    ws_exec.row_dimensions[5].height = 28

    ws_exec.merge_cells("A7:G7")
    ws_exec["A7"] = "Three Key Business Questions & Answers"
    ws_exec["A7"].font = Font(color="1B365D", bold=True, size=12)

    qas = [
        ("Q1. Which categories and sub-categories drive profit — and which lose money?",
         "Technology drives 50.8% of profit ($145.5K, 17.4% margin) and Office Supplies 42.8% ($122.5K, 17.0%). Furniture produces only 6.4% ($18.5K, 2.5% margin). Three sub-categories lose money: Tables (-$17,725), Bookcases (-$3,473), and Supplies (-$1,189)."),
        ("Q2. At what discount threshold do orders stop being profitable?",
         "20% discount is the cliff. Orders at 0% discount earn $321.0K (29.5% margin, 0% losses) and 1%–20% earn $100.8K (11.9% margin). Above 20%, average profit turns negative across every discount level, driving 88.7% of all loss dollars (-$138.5K of -$156.1K)."),
        ("Q3. Where and when is growth strongest — and where are the risks?",
         "Sales rose 51.4% (2015–2018), with Q4 generating 38.2% of annual sales ($878.1K). Central has the lowest margin (7.9%) from 24.0% avg discounts (Texas -$25.7K, Illinois -$12.6K). West leads profit ($108.4K) but carries a 15.3% return rate — 3x–4x higher than other regions."),
    ]
    r = 8
    for q, a in qas:
        ws_exec.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        qc = ws_exec.cell(row=r, column=1, value=q)
        qc.font = Font(bold=True, color="1B365D", size=10.5)
        qc.fill = sub_fill
        qc.border = border
        ws_exec.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=7)
        ac = ws_exec.cell(row=r + 1, column=1, value=a)
        ac.alignment = Alignment(wrap_text=True, vertical="center")
        ac.border = border
        ws_exec.row_dimensions[r + 1].height = 38
        r += 3

    for col in range(1, 8):
        ws_exec.column_dimensions[get_column_letter(col)].width = 20

    # Helper to write summary sheets with dynamic formula columns
    def add_category_sheet():
        ws = wb.create_sheet("Category & Sub-Category")
        cat = orders.groupby("Category", as_index=False).agg(
            Rows=("Row ID", "count"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
            Return_Rate=("Returned", "mean"),
        ).sort_values("Profit", ascending=False)

        headers = ["Category", "Line Items", "Sales ($)", "Profit ($)", "Profit Margin %", "Sales Share %", "Profit Share %", "Avg Discount", "Return Rate"]
        ws.append(headers)
        style_table_header(ws, 1, len(headers))
        last_cat = 1 + len(cat)
        for idx, row in enumerate(cat.itertuples(index=False), start=2):
            ws.append([
                row.Category, int(row.Rows), round(row.Sales, 2), round(row.Profit, 2),
                f"=D{idx}/C{idx}", f"=C{idx}/$C${last_cat+1}", f"=D{idx}/$D${last_cat+1}",
                round(row.Avg_Discount, 4), round(row.Return_Rate, 4),
            ])
        ws.append([
            "Total", f"=SUM(B2:B{last_cat})", f"=SUM(C2:C{last_cat})", f"=SUM(D2:D{last_cat})",
            f"=D{last_cat+1}/C{last_cat+1}", f"=SUM(F2:F{last_cat})", f"=SUM(G2:G{last_cat})", "", "",
        ])
        for rr in range(2, last_cat + 2):
            ws.cell(rr, 2).number_format = "#,##0"
            ws.cell(rr, 3).number_format = "$#,##0.00"
            ws.cell(rr, 4).number_format = "$#,##0.00"
            ws.cell(rr, 5).number_format = "0.0%"
            ws.cell(rr, 6).number_format = "0.0%"
            ws.cell(rr, 7).number_format = "0.0%"
            ws.cell(rr, 8).number_format = "0.0%"
            ws.cell(rr, 9).number_format = "0.0%"
            for cc in range(1, len(headers) + 1):
                ws.cell(rr, cc).border = border
                if rr == last_cat + 1:
                    ws.cell(rr, cc).font = bold_font
                    ws.cell(rr, cc).fill = total_fill

        sub = orders.groupby(["Category", "Sub-Category"], as_index=False).agg(
            Rows=("Row ID", "count"),
            Quantity=("Quantity", "sum"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
            Return_Rate=("Returned", "mean"),
        ).sort_values("Profit", ascending=True)

        start = last_cat + 4
        s_headers = ["Category", "Sub-Category", "Line Items", "Quantity", "Sales ($)", "Profit ($)", "Profit Margin %", "Avg Discount", "Return Rate"]
        for c_i, h in enumerate(s_headers, start=1):
            ws.cell(start, c_i, h)
        style_table_header(ws, start, len(s_headers))
        for i, row in enumerate(sub.to_dict("records"), start=start + 1):
            vals = [row["Category"], row["Sub-Category"], int(row["Rows"]), int(row["Quantity"]), round(row["Sales"], 2), round(row["Profit"], 2), f"=F{i}/E{i}", round(row["Avg_Discount"], 4), round(row["Return_Rate"], 4)]
            for c_i, v in enumerate(vals, start=1):
                cell = ws.cell(i, c_i, v)
                cell.border = border
            ws.cell(i, 3).number_format = "#,##0"
            ws.cell(i, 4).number_format = "#,##0"
            ws.cell(i, 5).number_format = "$#,##0.00"
            ws.cell(i, 6).number_format = "$#,##0.00"
            ws.cell(i, 7).number_format = "0.0%"
            ws.cell(i, 8).number_format = "0.0%"
            ws.cell(i, 9).number_format = "0.0%"

        end_sub = start + len(sub)
        ws.conditional_formatting.add(
            f"F{start+1}:F{end_sub}",
            ColorScaleRule(start_type="min", start_color="F87171", mid_type="num", mid_value=0, mid_color="FFFFFF", end_type="max", end_color="34D399"),
        )
        chart = BarChart()
        chart.type = "bar"
        chart.title = "Total Profit by Sub-Category ($)"
        chart.y_axis.title = "Sub-Category"
        chart.x_axis.title = "Profit ($)"
        data_ref = Reference(ws, min_col=6, min_row=start, max_row=end_sub)
        cats_ref = Reference(ws, min_col=2, min_row=start + 1, max_row=end_sub)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.height = 12
        chart.width = 18
        ws.add_chart(chart, f"K{start}")
        ws.freeze_panes = "A2"
        auto_width(ws)

    def add_discount_sheet():
        ws = wb.create_sheet("Discount Analysis")
        disc = orders.groupby("Discount", as_index=False).agg(
            Rows=("Row ID", "count"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Loss_Rows=("Profit", lambda s: (s < 0).sum()),
        ).sort_values("Discount")
        headers = ["Discount Rate", "Line Items", "Sales ($)", "Profit ($)", "Profit Margin %", "Avg Profit / Row ($)", "Loss Rows", "Loss Row %"]
        ws.append(headers)
        style_table_header(ws, 1, len(headers))
        for idx, row in enumerate(disc.itertuples(index=False), start=2):
            ws.append([
                float(row.Discount), int(row.Rows), round(row.Sales, 2), round(row.Profit, 2),
                f"=D{idx}/C{idx}", f"=D{idx}/B{idx}", int(row.Loss_Rows), f"=G{idx}/B{idx}",
            ])
            ws.cell(idx, 1).number_format = "0%"
            ws.cell(idx, 2).number_format = "#,##0"
            ws.cell(idx, 3).number_format = "$#,##0.00"
            ws.cell(idx, 4).number_format = "$#,##0.00"
            ws.cell(idx, 5).number_format = "0.0%"
            ws.cell(idx, 6).number_format = "$#,##0.00"
            ws.cell(idx, 7).number_format = "#,##0"
            ws.cell(idx, 8).number_format = "0.0%"
            for cc in range(1, len(headers) + 1):
                ws.cell(idx, cc).border = border
        end_d = 1 + len(disc)
        ws.conditional_formatting.add(
            f"D2:D{end_d}",
            ColorScaleRule(start_type="min", start_color="F87171", mid_type="num", mid_value=0, mid_color="FFFFFF", end_type="max", end_color="34D399"),
        )
        chart = BarChart()
        chart.title = "Total Profit by Discount Rate ($)"
        chart.y_axis.title = "Profit ($)"
        chart.add_data(Reference(ws, min_col=4, min_row=1, max_row=end_d), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=end_d))
        chart.legend = None
        chart.height = 10
        chart.width = 16
        ws.add_chart(chart, "J2")
        ws.freeze_panes = "A2"
        auto_width(ws)

    def add_region_time_sheet():
        ws = wb.create_sheet("Region & Time Trends")
        reg = orders.groupby(["Region", "Regional Manager"], as_index=False).agg(
            Rows=("Row ID", "count"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
            Return_Rate=("Returned", "mean"),
        ).sort_values("Profit", ascending=False)
        headers = ["Region", "Manager", "Line Items", "Sales ($)", "Profit ($)", "Profit Margin %", "Avg Discount", "Return Rate"]
        ws.append(headers)
        style_table_header(ws, 1, len(headers))
        for idx, row in enumerate(reg.to_dict("records"), start=2):
            ws.append([row["Region"], row["Regional Manager"], int(row["Rows"]), round(row["Sales"], 2), round(row["Profit"], 2), f"=E{idx}/D{idx}", round(row["Avg_Discount"], 4), round(row["Return_Rate"], 4)])
            ws.cell(idx, 3).number_format = "#,##0"
            ws.cell(idx, 4).number_format = "$#,##0.00"
            ws.cell(idx, 5).number_format = "$#,##0.00"
            ws.cell(idx, 6).number_format = "0.0%"
            ws.cell(idx, 7).number_format = "0.0%"
            ws.cell(idx, 8).number_format = "0.0%"
            for cc in range(1, len(headers) + 1):
                ws.cell(idx, cc).border = border

        yr = orders.groupby("Year", as_index=False).agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"), Orders=("Order ID", "nunique"))
        start_y = 8
        yh = ["Year", "Unique Orders", "Sales ($)", "Profit ($)", "Profit Margin %", "Sales YoY %"]
        for c_i, h in enumerate(yh, start=1):
            ws.cell(start_y, c_i, h)
        style_table_header(ws, start_y, len(yh))
        for i, row in enumerate(yr.itertuples(index=False), start=start_y + 1):
            yoy = "" if i == start_y + 1 else f"=(C{i}-C{i-1})/C{i-1}"
            vals = [int(row.Year), int(row.Orders), round(row.Sales, 2), round(row.Profit, 2), f"=D{i}/C{i}", yoy]
            for c_i, v in enumerate(vals, start=1):
                cell = ws.cell(i, c_i, v)
                cell.border = border
            ws.cell(i, 2).number_format = "#,##0"
            ws.cell(i, 3).number_format = "$#,##0.00"
            ws.cell(i, 4).number_format = "$#,##0.00"
            ws.cell(i, 5).number_format = "0.0%"
            ws.cell(i, 6).number_format = "0.0%"

        mo = orders.groupby("Month", as_index=False).agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"), Orders=("Order ID", "nunique"))
        start_m = 15
        mh = ["Month #", "Month", "Orders", "Sales ($)", "Profit ($)", "Sales Share %"]
        month_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        for c_i, h in enumerate(mh, start=1):
            ws.cell(start_m, c_i, h)
        style_table_header(ws, start_m, len(mh))
        for i, row in enumerate(mo.itertuples(index=False), start=start_m + 1):
            vals = [int(row.Month), month_names[row.Month - 1], int(row.Orders), round(row.Sales, 2), round(row.Profit, 2), f"=D{i}/SUM($D${start_m+1}:$D${start_m+12})"]
            for c_i, v in enumerate(vals, start=1):
                cell = ws.cell(i, c_i, v)
                cell.border = border
            ws.cell(i, 3).number_format = "#,##0"
            ws.cell(i, 4).number_format = "$#,##0.00"
            ws.cell(i, 5).number_format = "$#,##0.00"
            ws.cell(i, 6).number_format = "0.0%"

        line = LineChart()
        line.title = "Cumulative Monthly Sales ($)"
        line.y_axis.title = "Sales ($)"
        line.add_data(Reference(ws, min_col=4, min_row=start_m, max_row=start_m + 12), titles_from_data=True)
        line.set_categories(Reference(ws, min_col=2, min_row=start_m + 1, max_row=start_m + 12))
        line.legend = None
        line.height = 10
        line.width = 16
        ws.add_chart(line, "J15")
        ws.freeze_panes = "A2"
        auto_width(ws)

    def add_state_sheet():
        ws = wb.create_sheet("State Performance")
        st = orders.groupby(["State", "Region"], as_index=False).agg(
            Orders=("Order ID", "nunique"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
            Return_Rate=("Returned", "mean"),
        ).sort_values("Profit", ascending=False)
        headers = ["State", "Region", "Unique Orders", "Sales ($)", "Profit ($)", "Profit Margin %", "Avg Discount", "Return Rate"]
        ws.append(headers)
        style_table_header(ws, 1, len(headers))
        for idx, row in enumerate(st.itertuples(index=False), start=2):
            ws.append([row.State, row.Region, int(row.Orders), round(row.Sales, 2), round(row.Profit, 2), f"=E{idx}/D{idx}", round(row.Avg_Discount, 4), round(row.Return_Rate, 4)])
            ws.cell(idx, 3).number_format = "#,##0"
            ws.cell(idx, 4).number_format = "$#,##0.00"
            ws.cell(idx, 5).number_format = "$#,##0.00"
            ws.cell(idx, 6).number_format = "0.0%"
            ws.cell(idx, 7).number_format = "0.0%"
            ws.cell(idx, 8).number_format = "0.0%"
            for cc in range(1, len(headers) + 1):
                ws.cell(idx, cc).border = border
        ws.conditional_formatting.add(
            f"E2:E{1+len(st)}",
            ColorScaleRule(start_type="min", start_color="F87171", mid_type="num", mid_value=0, mid_color="FFFFFF", end_type="max", end_color="34D399"),
        )
        ws.freeze_panes = "A2"
        auto_width(ws)

    add_category_sheet()
    add_discount_sheet()
    add_region_time_sheet()
    add_state_sheet()

    out_path = OUTPUTS_DIR / "sales_analysis_summary.xlsx"
    wb.save(out_path)
    return out_path


def compute_summary_metrics(orders: pd.DataFrame, dq: dict) -> dict:
    """Compute and return exact JSON-serializable KPIs backing the README answers."""
    total_sales = float(orders["Sales"].sum())
    total_profit = float(orders["Profit"].sum())
    yr = orders.groupby("Year")["Sales"].sum()
    yr_p = orders.groupby("Year")["Profit"].sum()
    sales_growth_pct = float((yr.loc[2018] / yr.loc[2015] - 1) * 100)
    sales_cagr_pct = float(((yr.loc[2018] / yr.loc[2015]) ** (1 / 3) - 1) * 100)
    profit_growth_pct = float((yr_p.loc[2018] / yr_p.loc[2015] - 1) * 100)

    hi_disc = orders[orders["Discount"] > 0.2]
    neg_rows = orders[orders["Profit"] < 0]
    hi_disc_neg = orders[(orders["Discount"] > 0.2) & (orders["Profit"] < 0)]

    q4 = orders[orders["Quarter"] == 4]
    nov = orders[orders["Month"] == 11]
    feb = orders[orders["Month"] == 2]

    metrics = {
        "data_quality": dq,
        "overall": {
            "total_sales": round(total_sales, 2),
            "total_profit": round(total_profit, 2),
            "profit_margin_pct": round(total_profit / total_sales * 100, 2),
            "unique_orders": int(orders["Order ID"].nunique()),
            "unique_customers": int(orders["Customer ID"].nunique()),
            "total_quantity": int(orders["Quantity"].sum()),
            "avg_order_value": round(float(orders.groupby("Order ID")["Sales"].sum().mean()), 2),
            "avg_ship_days": round(float(orders["Ship Days"].mean()), 2),
            "returned_line_items": int(orders["Returned"].sum()),
            "returned_line_rate_pct": round(float(orders["Returned"].mean() * 100), 2),
            "returned_unique_orders": int(orders.loc[orders["Returned"], "Order ID"].nunique()),
            "returned_order_rate_pct": round(
                float(orders.loc[orders["Returned"], "Order ID"].nunique() / orders["Order ID"].nunique() * 100), 2
            ),
            "returned_sales": round(float(orders.loc[orders["Returned"], "Sales"].sum()), 2),
        },
        "q1_categories": {},
        "q2_discounts": {
            "pearson_r_discount_vs_margin": round(float(orders["Discount"].corr(orders["Profit Margin"])), 4),
            "pearson_r_discount_vs_profit": round(float(orders["Discount"].corr(orders["Profit"])), 4),
            "negative_profit_rows": int(len(neg_rows)),
            "negative_profit_total_dollars": round(float(neg_rows["Profit"].sum()), 2),
            "gt_20_rows": int(len(hi_disc)),
            "gt_20_row_share_pct": round(len(hi_disc) / len(orders) * 100, 2),
            "gt_20_sales_share_pct": round(float(hi_disc["Sales"].sum() / total_sales * 100), 2),
            "gt_20_net_profit": round(float(hi_disc["Profit"].sum()), 2),
            "gt_20_loss_dollars": round(float(hi_disc_neg["Profit"].sum()), 2),
            "gt_20_share_of_all_loss_dollars_pct": round(
                float(hi_disc_neg["Profit"].sum() / neg_rows["Profit"].sum() * 100), 2
            ),
            "gt_20_share_of_all_loss_rows_pct": round(len(hi_disc_neg) / len(neg_rows) * 100, 2),
        },
        "q3_growth_and_regions": {
            "sales_2015": round(float(yr.loc[2015]), 2),
            "sales_2018": round(float(yr.loc[2018]), 2),
            "sales_growth_2015_2018_pct": round(sales_growth_pct, 2),
            "sales_cagr_pct": round(sales_cagr_pct, 2),
            "profit_2015": round(float(yr_p.loc[2015]), 2),
            "profit_2018": round(float(yr_p.loc[2018]), 2),
            "profit_growth_2015_2018_pct": round(profit_growth_pct, 2),
            "q4_sales": round(float(q4["Sales"].sum()), 2),
            "q4_sales_share_pct": round(float(q4["Sales"].sum() / total_sales * 100), 2),
            "q4_profit": round(float(q4["Profit"].sum()), 2),
            "q4_profit_share_pct": round(float(q4["Profit"].sum() / total_profit * 100), 2),
            "nov_sales": round(float(nov["Sales"].sum()), 2),
            "feb_sales": round(float(feb["Sales"].sum()), 2),
            "nov_to_feb_ratio": round(float(nov["Sales"].sum() / feb["Sales"].sum()), 2),
        },
    }

    for cat_name, grp in orders.groupby("Category"):
        metrics["q1_categories"][cat_name] = {
            "sales": round(float(grp["Sales"].sum()), 2),
            "sales_share_pct": round(float(grp["Sales"].sum() / total_sales * 100), 2),
            "profit": round(float(grp["Profit"].sum()), 2),
            "profit_share_pct": round(float(grp["Profit"].sum() / total_profit * 100), 2),
            "margin_pct": round(float(grp["Profit"].sum() / grp["Sales"].sum() * 100), 2),
        }

    return metrics


def main() -> None:
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    setup_plot_style()

    orders, people, returns, dq = load_and_prepare()
    plot_category_subcategory(orders)
    plot_discount_impact(orders)
    plot_growth_seasonality(orders)
    plot_regional_margin_returns(orders)
    plot_state_profit_extremes(orders)

    xlsx_path = build_excel_workbook(orders, people, returns)
    metrics = compute_summary_metrics(orders, dq)
    metrics_path = OUTPUTS_DIR / "key_metrics.json"
    metrics_path.write_text(json.dumps(metrics, indent=2), encoding="utf-8")

    print("Analysis complete!")
    print(f"Charts saved to: {CHARTS_DIR}")
    print(f"Excel report saved to: {xlsx_path}")
    print(f"Metrics saved to: {metrics_path}")
    print(json.dumps(metrics, indent=2))


if __name__ == "__main__":
    main()
