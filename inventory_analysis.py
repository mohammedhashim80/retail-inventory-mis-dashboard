"""
Analyse SAMPLE retail inventory data (see generate_sample_data.py).
Computes KPIs, writes results_summary.md, inventory_dashboard.png and
inventory_mis_dashboard.xlsx. Every number is calculated from the CSV.
Definitions:
  Inventory value   = stock_on_hand x unit_cost (latest month, Dec 2025)
  Low stock         = stock_on_hand < reorder_level (latest month)
  Overstock         = stock_on_hand > 3 x reorder_level (latest month)
  Dead stock        = sold <= 5 units in the last 3 months AND stock > reorder level
  Stock turnover    = annual cost of goods sold / average inventory value
Run:  python inventory_analysis.py
"""
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = Path(__file__).parent
NAVY, GREY = "1F3864", "F2F2F2"


def load():
    df = pd.read_csv(BASE / "data" / "inventory_sample.csv", parse_dates=["date"])
    df["sales_value"] = df["units_sold"] * df["unit_price"]
    df["cogs"] = df["units_sold"] * df["unit_cost"]
    df["gross_profit"] = df["sales_value"] - df["cogs"]
    df["inventory_value"] = df["stock_on_hand"] * df["unit_cost"]
    return df


def compute(df):
    latest_month = df["month"].max()
    latest = df[df["month"] == latest_month].copy()
    last3 = df[df["month"] >= "2025-10"].groupby("sku")["units_sold"].sum().rename("sold_last_3m")
    latest = latest.join(last3, on="sku")
    latest["is_low"] = latest["stock_on_hand"] < latest["reorder_level"]
    latest["is_over"] = latest["stock_on_hand"] > 3 * latest["reorder_level"]
    latest["is_dead"] = (latest["sold_last_3m"] <= 5) & (latest["stock_on_hand"] > latest["reorder_level"])

    avg_inventory_value = df.groupby("month")["inventory_value"].sum().mean()
    k = {
        "skus": int(df["sku"].nunique()), "rows": len(df), "latest_month": latest_month,
        "inventory_value": latest["inventory_value"].sum(),
        "avg_inventory_value": avg_inventory_value,
        "units_on_hand": int(latest["stock_on_hand"].sum()),
        "low_stock": int(latest["is_low"].sum()),
        "overstock": int(latest["is_over"].sum()),
        "dead_stock": int(latest["is_dead"].sum()),
        "dead_value": latest.loc[latest["is_dead"], "inventory_value"].sum(),
        "total_units_sold": int(df["units_sold"].sum()),
        "total_sales": df["sales_value"].sum(),
        "total_profit": df["gross_profit"].sum(),
    }
    k["margin_pct"] = k["total_profit"] / k["total_sales"] * 100
    k["turnover"] = df["cogs"].sum() / avg_inventory_value

    by_category = (df.groupby("category")
                   .agg(units_sold=("units_sold", "sum"), sales_value=("sales_value", "sum"),
                        gross_profit=("gross_profit", "sum"))
                   .join(latest.groupby("category").agg(
                       skus=("sku", "count"), inventory_value=("inventory_value", "sum"),
                       low_stock=("is_low", "sum"))))
    by_category["margin_pct"] = by_category["gross_profit"] / by_category["sales_value"] * 100
    by_category = by_category.sort_values("sales_value", ascending=False)

    monthly = df.groupby("month").agg(units_sold=("units_sold", "sum"),
                                      sales_value=("sales_value", "sum"),
                                      inventory_value=("inventory_value", "sum"))
    by_store = (latest.groupby("warehouse_store")
                .agg(skus=("sku", "count"), inventory_value=("inventory_value", "sum"),
                     low_stock=("is_low", "sum"), dead_stock=("is_dead", "sum"))
                .sort_values("inventory_value", ascending=False))
    sku_sales = (df.groupby(["sku", "product", "category"])
                 .agg(units_sold=("units_sold", "sum"), sales_value=("sales_value", "sum"),
                      gross_profit=("gross_profit", "sum")).reset_index())
    sku_sales["margin_pct"] = sku_sales["gross_profit"] / sku_sales["sales_value"] * 100
    top_skus = sku_sales.sort_values("sales_value", ascending=False).head(10)
    low_list = (latest[latest["is_low"]]
                .sort_values("stock_on_hand")
                [["sku", "product", "category", "warehouse_store", "stock_on_hand", "reorder_level"]])
    dead_list = (latest[latest["is_dead"]].sort_values("inventory_value", ascending=False)
                 [["sku", "product", "category", "stock_on_hand", "sold_last_3m", "inventory_value"]])
    return k, by_category, monthly, by_store, top_skus, low_list, dead_list


def write_summary(k, by_category, monthly, by_store, top_skus):
    top_cat, bot_cat = by_category.index[0], by_category.index[-1]
    best_month = monthly["sales_value"].idxmax()
    lines = [
        "# Results Summary — Retail Inventory & Stock MIS Analysis",
        "",
        "> **Sample data:** all figures below were computed by `inventory_analysis.py` from",
        "> `data/inventory_sample.csv`, synthetic data generated by `generate_sample_data.py`",
        "> (seed 7). This is practice/portfolio data, not real company data. Currency: AED (sample).",
        "",
        "## Headline KPIs",
        "",
        f"- **SKUs tracked:** {k['skus']} over 12 months ({k['rows']:,} SKU-month rows)",
        f"- **Inventory value ({k['latest_month']}):** AED {k['inventory_value']:,.0f} "
        f"({k['units_on_hand']:,} units on hand; 12-month average AED {k['avg_inventory_value']:,.0f})",
        f"- **Total sales value (12 months):** AED {k['total_sales']:,.0f} from {k['total_units_sold']:,} units sold",
        f"- **Gross profit:** AED {k['total_profit']:,.0f}  |  **Gross margin:** {k['margin_pct']:.1f}%",
        f"- **Stock turnover:** {k['turnover']:.2f}x per year (annual COGS / average inventory value)",
        f"- **Low-stock SKUs** (below reorder level, {k['latest_month']}): {k['low_stock']} of {k['skus']}",
        f"- **Overstock SKUs** (stock > 3x reorder level): {k['overstock']}",
        f"- **Dead-stock SKUs** (<=5 units sold in last 3 months, stock above reorder): {k['dead_stock']}, "
        f"tying up AED {k['dead_value']:,.0f} of inventory value",
        "",
        "## Key findings (from the sample data)",
        "",
        f"1. **{top_cat}** is the top category by sales value (AED {by_category.loc[top_cat, 'sales_value']:,.0f}, "
        f"margin {by_category.loc[top_cat, 'margin_pct']:.1f}%).",
        f"2. **{bot_cat}** is the lowest category by sales value (AED {by_category.loc[bot_cat, 'sales_value']:,.0f}, "
        f"margin {by_category.loc[bot_cat, 'margin_pct']:.1f}%).",
        f"3. Highest margin category: **{by_category['margin_pct'].idxmax()}** at {by_category['margin_pct'].max():.1f}%.",
        f"4. Best sales month was **{best_month}** (AED {monthly.loc[best_month, 'sales_value']:,.0f}).",
        f"5. **{by_store.index[0]}** holds the most inventory value (AED {by_store.iloc[0]['inventory_value']:,.0f}).",
        f"6. Top SKU by sales value: **{top_skus.iloc[0]['sku']} {top_skus.iloc[0]['product']}** "
        f"(AED {top_skus.iloc[0]['sales_value']:,.0f}).",
        "",
        "## By category (12 months; inventory = latest month)",
        "",
        "| Category | SKUs | Units sold | Sales value (AED) | Gross profit (AED) | Margin % | Inventory value (AED) | Low-stock SKUs |",
        "|---|---:|---:|---:|---:|---:|---:|---:|",
    ]
    for c, r in by_category.iterrows():
        lines.append(f"| {c} | {int(r['skus'])} | {int(r['units_sold']):,} | {r['sales_value']:,.0f} | "
                     f"{r['gross_profit']:,.0f} | {r['margin_pct']:.1f}% | {r['inventory_value']:,.0f} | {int(r['low_stock'])} |")
    lines += ["", "## Monthly trend", "", "| Month | Units sold | Sales value (AED) | Inventory value (AED) |", "|---|---:|---:|---:|"]
    for m, r in monthly.iterrows():
        lines.append(f"| {m} | {int(r['units_sold']):,} | {r['sales_value']:,.0f} | {r['inventory_value']:,.0f} |")
    lines += ["", "## Top 10 SKUs by sales value", "", "| SKU | Product | Category | Units sold | Sales value (AED) | Margin % |",
              "|---|---|---|---:|---:|---:|"]
    for _, r in top_skus.iterrows():
        lines.append(f"| {r['sku']} | {r['product']} | {r['category']} | {int(r['units_sold']):,} | {r['sales_value']:,.0f} | {r['margin_pct']:.1f}% |")
    lines.append("")
    (BASE / "results_summary.md").write_text("\n".join(lines), encoding="utf-8")
    print("Wrote results_summary.md")


def chart(k, by_category, monthly):
    fig, axes = plt.subplots(2, 2, figsize=(13, 8))
    fig.suptitle("Retail Inventory & Stock MIS — Dashboard\n(Sample / practice data, generated with seed 7 — not real company data)",
                 fontsize=13, fontweight="bold", color="#1F3864")
    ax = axes[0, 0]
    ax.bar(monthly.index, monthly["sales_value"] / 1000, color="#2E75B6")
    ax.set_title("Sales value per month (AED '000)"); ax.tick_params(axis="x", rotation=45, labelsize=8)
    ax = axes[0, 1]
    ax.barh(by_category.index[::-1], by_category["sales_value"][::-1] / 1000, color="#ED7D31")
    ax.set_title("Sales value by category, 12 months (AED '000)")
    ax = axes[1, 0]
    ax.plot(monthly.index, monthly["inventory_value"] / 1000, marker="o", color="#548235")
    ax.set_title("Inventory value at month end (AED '000)")
    ax.tick_params(axis="x", rotation=45, labelsize=8)
    ax = axes[1, 1]
    labels = ["Low stock", "Overstock", "Dead stock"]
    values = [k["low_stock"], k["overstock"], k["dead_stock"]]
    ax.bar(labels, values, color=["#C00000", "#BF8F00", "#595959"])
    ax.set_title(f"Stock alerts, {k['latest_month']} (of {k['skus']} SKUs)"); ax.set_ylabel("SKUs")
    for i, v in enumerate(values):
        ax.text(i, v + 0.4, str(v), ha="center", fontsize=10)
    fig.tight_layout(rect=[0, 0, 1, 0.92])
    fig.savefig(BASE / "inventory_dashboard.png", dpi=150)
    plt.close(fig)
    print("Wrote inventory_dashboard.png")


def excel(k, by_category, monthly, by_store, top_skus, low_list, dead_list):
    wb = Workbook(); ws = wb.active; ws.title = "Dashboard"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    title_font = Font(name="Calibri", size=16, bold=True, color=NAVY)
    head_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor=NAVY)
    kpi_fill = PatternFill("solid", fgColor="DDEBF7")
    thin = Border(*[Side(style="thin", color="B4C6E7")] * 4)
    ws.merge_cells("A1:F1"); ws["A1"] = "Retail Inventory & Stock MIS — Dashboard"; ws["A1"].font = title_font
    ws.merge_cells("A2:F2")
    ws["A2"] = "Sample / practice data (generated, seed 7) — not real company data. Source: data/inventory_sample.csv"
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")
    kpis = [("SKUs tracked", f"{k['skus']}"), (f"Inventory value ({k['latest_month']})", f"AED {k['inventory_value']:,.0f}"),
            ("Units on hand", f"{k['units_on_hand']:,}"), ("Sales value (12 months)", f"AED {k['total_sales']:,.0f}"),
            ("Units sold (12 months)", f"{k['total_units_sold']:,}"), ("Gross margin", f"{k['margin_pct']:.1f}%"),
            ("Stock turnover (x/year)", f"{k['turnover']:.2f}"), ("Low-stock SKUs", f"{k['low_stock']}"),
            ("Overstock SKUs", f"{k['overstock']}"), ("Dead-stock SKUs", f"{k['dead_stock']}"),
            ("Dead-stock value", f"AED {k['dead_value']:,.0f}")]
    r = 4
    ws.cell(row=r, column=1, value="Key Performance Indicators").font = Font(bold=True, size=12, color=NAVY); r += 1
    for label, value in kpis:
        ws.cell(row=r, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=r, column=2, value=value); c.fill = kpi_fill; c.alignment = Alignment(horizontal="center")
        for col in (1, 2):
            ws.cell(row=r, column=col).border = thin
        r += 1

    def table(start_row, title, headers, rows):
        ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=12, color=NAVY)
        hr = start_row + 1
        for j, h in enumerate(headers, 1):
            c = ws.cell(row=hr, column=j, value=h); c.font = head_font; c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        for i, row in enumerate(rows):
            for j, v in enumerate(row, 1):
                c = ws.cell(row=hr + 1 + i, column=j, value=v); c.border = thin
                if i % 2:
                    c.fill = PatternFill("solid", fgColor=GREY)
        return hr + 1 + len(rows) + 1

    r += 1
    r = table(r, "By category (12 months; inventory = latest month)",
              ["Category", "Units sold", "Sales value (AED)", "Margin %", "Inventory value (AED)", "Low-stock SKUs"],
              [[c, int(x.units_sold), round(x.sales_value), round(x.margin_pct, 1),
                round(x.inventory_value), int(x.low_stock)] for c, x in by_category.iterrows()])
    r = table(r, "Monthly trend", ["Month", "Units sold", "Sales value (AED)", "Inventory value (AED)"],
              [[m, int(x.units_sold), round(x.sales_value), round(x.inventory_value)] for m, x in monthly.iterrows()])
    r = table(r, "By warehouse / store (latest month)", ["Warehouse / Store", "SKUs", "Inventory value (AED)", "Low-stock", "Dead-stock"],
              [[s, int(x.skus), round(x.inventory_value), int(x.low_stock), int(x.dead_stock)] for s, x in by_store.iterrows()])
    r = table(r, "Top 10 SKUs by sales value", ["SKU", "Product", "Category", "Units sold", "Sales value (AED)", "Margin %"],
              [[x.sku, x.product, x.category, int(x.units_sold), round(x.sales_value), round(x.margin_pct, 1)]
               for x in top_skus.itertuples()])
    for col, w in zip("ABCDEF", [30, 30, 20, 16, 22, 16]):
        ws.column_dimensions[col].width = w
    ws.print_title_rows = "1:2"

    for sheet_name, frame, note in [
            ("Low_Stock", low_list, f"Low-stock SKUs in {k['latest_month']} (sample data) — reorder review list"),
            ("Dead_Stock", dead_list, "Dead-stock SKUs (sample data): <=5 units sold in last 3 months, stock above reorder level")]:
        ds = wb.create_sheet(sheet_name)
        ds.merge_cells("A1:F1"); ds["A1"] = note; ds["A1"].font = Font(bold=True, color=NAVY)
        headers = list(frame.columns)
        for j, h in enumerate(headers, 1):
            c = ds.cell(row=3, column=j, value=h); c.font = head_font; c.fill = head_fill
        for i, (_, x) in enumerate(frame.iterrows()):
            for j, v in enumerate(x, 1):
                c = ds.cell(row=4 + i, column=j, value=round(v, 2) if isinstance(v, float) else v)
                c.border = thin
                if i % 2:
                    c.fill = PatternFill("solid", fgColor=GREY)
        for col in range(1, len(headers) + 1):
            ds.column_dimensions[get_column_letter(col)].width = 24
        ds.freeze_panes = "A4"
    wb.save(BASE / "inventory_mis_dashboard.xlsx")
    print("Wrote inventory_mis_dashboard.xlsx")


def main():
    df = load()
    k, by_category, monthly, by_store, top_skus, low_list, dead_list = compute(df)
    write_summary(k, by_category, monthly, by_store, top_skus)
    chart(k, by_category, monthly)
    excel(k, by_category, monthly, by_store, top_skus, low_list, dead_list)
    print(f"KPIs: SKUs={k['skus']} inventory=AED {k['inventory_value']:,.0f} sales=AED {k['total_sales']:,.0f} "
          f"margin={k['margin_pct']:.1f}% turnover={k['turnover']:.2f}x low={k['low_stock']} "
          f"over={k['overstock']} dead={k['dead_stock']} (AED {k['dead_value']:,.0f})")


if __name__ == "__main__":
    main()
