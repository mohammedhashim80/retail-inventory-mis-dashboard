"""
Generate SAMPLE retail inventory / sales data for portfolio demonstration.

This is NOT real company data. It is synthetic data created with a fixed
random seed so anyone can reproduce the exact same CSV.
Run:  python generate_sample_data.py
Output: data/inventory_sample.csv  (one row per SKU per month, 12 months)
"""
import numpy as np
import pandas as pd
from pathlib import Path

SEED = 7
rng = np.random.default_rng(SEED)

# category -> (example product names, unit cost range AED, markup range, monthly demand range)
CATALOG = {
    "Electronics": (["Wireless Mouse", "Bluetooth Headphones", "USB-C Charger", "Laptop Stand",
                     "Smart Watch", "Power Bank", "Webcam", "Keyboard"], (25, 450), (1.35, 1.8), (8, 65)),
    "Home & Kitchen": (["Air Fryer", "Electric Kettle", "Blender", "Non-Stick Pan",
                        "Dinner Set", "Storage Box", "Table Lamp", "Vacuum Cleaner"], (30, 350), (1.4, 1.9), (6, 50)),
    "Clothing": (["Cotton T-Shirt", "Denim Jeans", "Hoodie", "Running Shoes",
                  "Cap", "Summer Dress", "Formal Shirt", "Socks Pack"], (15, 180), (1.6, 2.4), (12, 90)),
    "Beauty & Personal Care": (["Shampoo", "Face Serum", "Moisturizer", "Perfume",
                                "Hair Dryer", "Sunscreen", "Lipstick", "Body Lotion"], (10, 160), (1.7, 2.6), (15, 100)),
    "Sports & Fitness": (["Yoga Mat", "Dumbbell Set", "Resistance Bands", "Water Bottle",
                          "Cycling Gloves", "Football", "Skipping Rope", "Gym Bag"], (12, 220), (1.45, 2.0), (5, 45)),
    "Office Supplies": (["Notebook Pack", "Ballpoint Pens", "Desk Organizer", "Printer Paper",
                         "Stapler", "File Folders", "Whiteboard Markers", "Calculator"], (5, 90), (1.5, 2.2), (12, 110)),
}
STORES = ["Dubai Mall Store", "Deira Store", "Sharjah Store", "Main Warehouse"]
MONTHS = pd.period_range("2025-01", "2025-12", freq="M")
# Sample seasonality: stronger sales in Nov-Dec
SEASON = np.array([0.92, 0.90, 0.98, 1.0, 1.02, 0.95, 0.90, 0.93, 1.0, 1.05, 1.22, 1.30])


def main():
    rows = []
    sku_no = 0
    for category, (products, cost_range, markup_range, demand_range) in CATALOG.items():
        for product in products:
            for variant in ["A", "B", "C"]:  # 3 variants per product -> 144 SKUs total
                sku_no += 1
                sku = f"SKU-{sku_no:03d}"
                store = STORES[rng.integers(0, len(STORES))]
                unit_cost = round(float(rng.uniform(*cost_range)), 2)
                unit_price = round(unit_cost * float(rng.uniform(*markup_range)), 2)
                base_demand = float(rng.uniform(*demand_range))
                # ~12% of SKUs are slow/dead stock in this sample; ~15% run lean
                profile = rng.random()
                if profile < 0.12:
                    demand_factor, stock_factor = 0.02, 3.0      # dead stock: barely sells, shelf stays full
                elif profile < 0.27:
                    demand_factor, stock_factor = 1.15, 0.9      # low-stock risk: lean cover
                else:
                    demand_factor, stock_factor = 1.0, 2.9       # ~2.9 months of cover
                reorder_level = max(5, int(base_demand * 0.7))
                target_stock = base_demand * stock_factor
                stock = int(target_stock * rng.uniform(0.85, 1.15))
                for i, month in enumerate(MONTHS):
                    expected = base_demand * demand_factor * SEASON[i]
                    units_sold = int(min(stock, max(0, rng.normal(expected, expected * 0.25 + 1))))
                    stock_after = stock - units_sold
                    rows.append({
                        "date": str(month.to_timestamp().date()),
                        "month": str(month),
                        "sku": sku,
                        "product": f"{product} {variant}",
                        "category": category,
                        "warehouse_store": store,
                        "stock_on_hand": stock_after,
                        "reorder_level": reorder_level,
                        "unit_cost": unit_cost,
                        "unit_price": unit_price,
                        "units_sold": units_sold,
                    })
                    # Replenishment: normally restock back towards target cover;
                    # lean SKUs are restocked late, dead stock is not reordered.
                    if demand_factor < 0.1:
                        stock = stock_after
                    elif stock_factor < 1.5 and rng.random() < 0.45:
                        stock = stock_after + int(base_demand * rng.uniform(0.2, 0.6))  # delayed top-up
                    else:
                        stock = max(stock_after, int(target_stock * rng.uniform(0.85, 1.15)))
    df = pd.DataFrame(rows).sort_values(["month", "sku"]).reset_index(drop=True)
    out = Path(__file__).parent / "data" / "inventory_sample.csv"
    out.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(out, index=False)
    print(f"Wrote {len(df):,} SAMPLE rows ({df['sku'].nunique()} SKUs x 12 months) -> {out}")


if __name__ == "__main__":
    main()
