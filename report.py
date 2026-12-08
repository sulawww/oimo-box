"""
Oimo Box (Bishkek Boorsok & Pastry Delivery) - Automated Analytics & Alert Script
Reads data.csv and generates:
  1. report.xlsx (Product Summary, District Summary, Raw Orders - all amounts in som)
  2. chart.png (Primary bar chart: Product Net Revenue Kept vs. Refund Losses)
  3. chart_districts.png (Bonus second chart: District Net Revenue Kept vs. Late/Cold Losses)
  4. alerts.txt (Automated anomaly alerts for high product loss and high district loss)
"""

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import matplotlib.pyplot as plt
import numpy as np


PRODUCT_LOSS_THRESHOLD_PCT = 20.0
DISTRICT_LOSS_THRESHOLD_PCT = 25.0


def build_summary(df: pd.DataFrame, group_col: str) -> pd.DataFrame:
    summary = (
        df.groupby(group_col, as_index=False)
        .agg(
            orders=("date", "count"),
            units_sold=("units_sold", "sum"),
            gross_revenue_som=("revenue_som", "sum"),
            refund_loss_som=("refund_loss_som", "sum"),
            net_revenue_som=("net_revenue_som", "sum"),
        )
        .sort_values("net_revenue_som", ascending=False)
        .reset_index(drop=True)
    )
    summary["loss_rate_pct"] = (
        summary["refund_loss_som"] / summary["gross_revenue_som"] * 100
    ).round(1)
    return summary


def style_sheet(ws, df_table: pd.DataFrame, title_text: str, add_grand_total: bool = True):
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=13, bold=True, color="1F4E78")
    total_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
    total_font = Font(name="Calibri", size=11, bold=True, color="000000")
    alert_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    ws["A1"] = title_text
    ws["A1"].font = title_font

    headers = list(df_table.columns)
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions[3].height = 28

    for row_offset, row_vals in enumerate(df_table.itertuples(index=False), start=4):
        is_high_loss = False
        if "Loss Rate (%)" in headers:
            rate_idx = headers.index("Loss Rate (%)")
            if row_vals[rate_idx] >= 20.0:
                is_high_loss = True

        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=row_offset, column=col_idx, value=val)
            cell.border = thin_border
            col_name = headers[col_idx - 1]
            if "(som)" in col_name:
                cell.number_format = '#,##0 "som"'
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in ("Orders", "Units Sold"):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name == "Loss Rate (%)":
                cell.number_format = "0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if is_high_loss:
                cell.fill = alert_fill

    if add_grand_total:
        total_row = 4 + len(df_table)
        ws.cell(row=total_row, column=1, value="Grand Total")
        for col_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=total_row, column=col_idx)
            cell.fill = total_fill
            cell.font = total_font
            cell.border = Border(
                top=Side(style="medium", color="1F4E78"),
                bottom=Side(style="double", color="1F4E78"),
                left=Side(style="thin", color="D9D9D9"),
                right=Side(style="thin", color="D9D9D9"),
            )
            if col_idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif col_name in ("Orders", "Units Sold"):
                cell.value = int(df_table[col_name].sum())
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif "(som)" in col_name:
                cell.value = int(df_table[col_name].sum())
                cell.number_format = '#,##0 "som"'
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name == "Loss Rate (%)":
                total_gross = df_table["Gross Revenue (som)"].sum()
                total_loss = df_table["Refund Loss (som)"].sum()
                cell.value = round(total_loss / total_gross * 100, 1) if total_gross else 0.0
                cell.number_format = "0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    for col_idx in range(1, len(headers) + 1):
        max_len = len(str(headers[col_idx - 1]))
        for r in range(4, 4 + len(df_table) + (1 if add_grand_total else 0)):
            val = ws.cell(row=r, column=col_idx).value
            if val is not None:
                text_len = len(str(val)) + (4 if "(som)" in headers[col_idx - 1] else 0)
                max_len = max(max_len, text_len)
        ws.column_dimensions[get_column_letter(col_idx)].width = max(max_len + 4, 14)


def write_excel_report(prod_summary: pd.DataFrame, dist_summary: pd.DataFrame, df_raw: pd.DataFrame):
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Summary by Product"
    prod_export = prod_summary.rename(
        columns={
            "product": "Product",
            "orders": "Orders",
            "units_sold": "Units Sold",
            "gross_revenue_som": "Gross Revenue (som)",
            "refund_loss_som": "Refund Loss (som)",
            "net_revenue_som": "Net Revenue (som)",
            "loss_rate_pct": "Loss Rate (%)",
        }
    )
    style_sheet(ws1, prod_export, "Oimo Box (Bishkek) - Sales & Refund Summary by Product (in som)", add_grand_total=True)

    ws2 = wb.create_sheet(title="Summary by District")
    dist_export = dist_summary.rename(
        columns={
            "district": "District",
            "orders": "Orders",
            "units_sold": "Units Sold",
            "gross_revenue_som": "Gross Revenue (som)",
            "refund_loss_som": "Refund Loss (som)",
            "net_revenue_som": "Net Revenue (som)",
            "loss_rate_pct": "Loss Rate (%)",
        }
    )
    style_sheet(ws2, dist_export, "Oimo Box (Bishkek) - Sales & Refund Summary by District (in som)", add_grand_total=True)

    ws3 = wb.create_sheet(title="Raw Orders")
    raw_export = df_raw[["date", "district", "product", "units_sold", "revenue_som", "refund_loss_som", "net_revenue_som"]].rename(
        columns={
            "date": "Date",
            "district": "District",
            "product": "Product",
            "units_sold": "Units Sold",
            "revenue_som": "Gross Revenue (som)",
            "refund_loss_som": "Refund Loss (som)",
            "net_revenue_som": "Net Revenue (som)",
        }
    )
    style_sheet(ws3, raw_export, "Oimo Box (Bishkek) - Raw Order Log (Nov 16 - Nov 29, 2026)", add_grand_total=True)

    wb.save("report.xlsx")


def plot_product_chart(prod_summary: pd.DataFrame):
    plt.rcParams["font.sans-serif"] = "DejaVu Sans"
    fig, ax = plt.subplots(figsize=(10, 6))

    products = prod_summary["product"].tolist()
    net_vals = prod_summary["net_revenue_som"].tolist()
    loss_vals = prod_summary["refund_loss_som"].tolist()
    loss_rates = prod_summary["loss_rate_pct"].tolist()

    x = np.arange(len(products))
    width = 0.56

    net_colors = ["#2A6F97" if r < PRODUCT_LOSS_THRESHOLD_PCT else "#D97706" for r in loss_rates]
    ax.bar(x, net_vals, width, label="Net Revenue Kept (som)", color=net_colors, edgecolor="white")
    ax.bar(
        x,
        loss_vals,
        width,
        bottom=net_vals,
        label="Refund & Spoilage Loss (som)",
        color="#D62828",
        alpha=0.88,
        edgecolor="white",
        hatch="//",
    )

    top_prod = prod_summary.iloc[0]
    worst_prod = prod_summary.loc[prod_summary["loss_rate_pct"].idxmax()]
    total_net = prod_summary["net_revenue_som"].sum()
    top_share = round(top_prod["net_revenue_som"] / total_net * 100)

    ax.set_title(
        f"{top_prod['product']} brings {top_share}% of net sales, while {worst_prod['product']} loses {worst_prod['loss_rate_pct']:.1f}% to refunds",
        fontsize=12.5,
        fontweight="bold",
        pad=16,
        color="#1A1A1A",
    )
    ax.set_ylabel("Amount (som)", fontsize=11, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(products, fontsize=10.5)
    ax.set_ylim(0, max(prod_summary["gross_revenue_som"]) * 1.24)
    ax.yaxis.grid(True, linestyle="--", alpha=0.4)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    for idx, (net, loss, rate) in enumerate(zip(net_vals, loss_vals, loss_rates)):
        gross = net + loss
        ax.text(
            idx,
            gross + 350,
            f"Gross: {gross:,} som\nNet: {net:,} | Loss: {rate:.1f}%",
            ha="center",
            va="bottom",
            fontsize=9,
            fontweight="bold" if rate >= PRODUCT_LOSS_THRESHOLD_PCT else "normal",
            color="#B91C1C" if rate >= PRODUCT_LOSS_THRESHOLD_PCT else "#1F2937",
        )

    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9)
    plt.tight_layout()
    plt.savefig("chart.png", dpi=200)
    plt.close()


def plot_district_chart(dist_summary: pd.DataFrame):
    plt.rcParams["font.sans-serif"] = "DejaVu Sans"
    fig, ax = plt.subplots(figsize=(10, 6))

    districts = dist_summary["district"].tolist()
    net_vals = dist_summary["net_revenue_som"].tolist()
    loss_vals = dist_summary["refund_loss_som"].tolist()
    loss_rates = dist_summary["loss_rate_pct"].tolist()

    x = np.arange(len(districts))
    width = 0.56

    net_colors = ["#2B9348" if r < DISTRICT_LOSS_THRESHOLD_PCT else "#E07A5F" for r in loss_rates]
    ax.bar(x, net_vals, width, label="Net Revenue Kept (som)", color=net_colors, edgecolor="white")
    ax.bar(
        x,
        loss_vals,
        width,
        bottom=net_vals,
        label="Late/Cold Refund Loss (som)",
        color="#C1121F",
        alpha=0.88,
        edgecolor="white",
        hatch="//",
    )

    worst_dist = dist_summary.loc[dist_summary["loss_rate_pct"].idxmax()]
    best_dist = dist_summary.iloc[0]

    ax.set_title(
        f"{best_dist['district']} drives {best_dist['net_revenue_som']:,} som net, while {worst_dist['district']} loses {worst_dist['loss_rate_pct']:.1f}% to late deliveries",
        fontsize=12,
        fontweight="bold",
        pad=16,
        color="#1A1A1A",
    )
    ax.set_ylabel("Amount (som)", fontsize=11, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(districts, fontsize=10.5)
    ax.set_ylim(0, max(dist_summary["gross_revenue_som"]) * 1.24)
    ax.yaxis.grid(True, linestyle="--", alpha=0.4)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    for idx, (net, loss, rate) in enumerate(zip(net_vals, loss_vals, loss_rates)):
        gross = net + loss
        ax.text(
            idx,
            gross + 350,
            f"Gross: {gross:,} som\nNet: {net:,} | Loss: {rate:.1f}%",
            ha="center",
            va="bottom",
            fontsize=9,
            fontweight="bold" if rate >= DISTRICT_LOSS_THRESHOLD_PCT else "normal",
            color="#B91C1C" if rate >= DISTRICT_LOSS_THRESHOLD_PCT else "#1F2937",
        )

    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9)
    plt.tight_layout()
    plt.savefig("chart_districts.png", dpi=200)
    plt.close()


def generate_alerts(df: pd.DataFrame, prod_summary: pd.DataFrame, dist_summary: pd.DataFrame):
    alerts = []

    bad_products = prod_summary[prod_summary["loss_rate_pct"] > PRODUCT_LOSS_THRESHOLD_PCT]
    for _, row in bad_products.iterrows():
        refunded_orders = int(
            df[(df["product"] == row["product"]) & (df["refund_loss_som"] > 0)].shape[0]
        )
        alerts.append(
            f"ALERT [Rule 1 - Product Spoilage/Packaging]: {row['product']} had "
            f"{int(row['refund_loss_som']):,} som in refunds across {refunded_orders} of "
            f"{int(row['orders'])} orders ({row['loss_rate_pct']:.1f}% loss rate, threshold > "
            f"{PRODUCT_LOSS_THRESHOLD_PCT:.0f}%) - replace kaymak container seal & switch to chilled thermal pouches!"
        )

    bad_districts = dist_summary[dist_summary["loss_rate_pct"] > DISTRICT_LOSS_THRESHOLD_PCT]
    for _, row in bad_districts.iterrows():
        refunded_orders = int(
            df[(df["district"] == row["district"]) & (df["refund_loss_som"] > 0)].shape[0]
        )
        alerts.append(
            f"ALERT [Rule 2 - District Logistics Delay]: {row['district']} lost "
            f"{int(row['refund_loss_som']):,} som across {refunded_orders} of "
            f"{int(row['orders'])} orders ({row['loss_rate_pct']:.1f}% loss rate, threshold > "
            f"{DISTRICT_LOSS_THRESHOLD_PCT:.0f}%) - courier delays cause cold food; restrict zone to morning pre-orders or add thermal bags!"
        )

    if not alerts:
        alerts.append("OK: All products and districts are within acceptable refund thresholds.")

    with open("alerts.txt", "w", encoding="utf-8") as f:
        for line in alerts:
            print(line)
            f.write(line + "\n")


def main():
    df = pd.read_csv("data.csv")
    df["net_revenue_som"] = df["revenue_som"] - df["refund_loss_som"]

    prod_summary = build_summary(df, "product")
    dist_summary = build_summary(df, "district")

    write_excel_report(prod_summary, dist_summary, df)
    plot_product_chart(prod_summary)
    plot_district_chart(dist_summary)
    generate_alerts(df, prod_summary, dist_summary)
    print("Generated report.xlsx, chart.png, chart_districts.png, and alerts.txt successfully.")


if __name__ == "__main__":
    main()