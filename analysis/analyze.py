"""
Reproduces the FASTREACH dashboard numbers straight from the Excel workbook.

Run:  python3 analysis/analyze.py
It writes analysis/output/kpis.json, three ranking CSVs and a PNG chart.
"""

import json
from pathlib import Path

import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parent.parent
WORKBOOK = ROOT / "excel" / "Saudi_Delivery_Mini_ERP_Pro.xlsx"
OUT = ROOT / "analysis" / "output"
OUT.mkdir(parents=True, exist_ok=True)

# The workbook ships an Arabic and an English friendly layout; read the data tables by name.
xl = pd.ExcelFile(WORKBOOK)
orders = pd.read_excel(xl, "Orders")
revenue = pd.read_excel(xl, "Revenue")
expenses = pd.read_excel(xl, "Expenses")
cod = pd.read_excel(xl, "COD")

orders["OrderDate"] = pd.to_datetime(orders["OrderDate"], errors="coerce")

total_orders = len(orders)
delivered = int((orders["Status"].astype(str).str.lower() == "delivered").sum())
success_rate = delivered / total_orders if total_orders else 0

total_revenue = float(revenue["Amount"].sum())
total_expenses = float(expenses["Amount"].sum())
net_profit = total_revenue - total_expenses
profit_margin = (net_profit / total_revenue) if total_revenue else 0

cod_collected = float(cod["CollectedAmount"].sum())
cod_pending = float(cod["PendingAmount"].sum())

avg_delivery = float(pd.to_numeric(orders["DeliveryMinutes"], errors="coerce").mean())

# Data quality check worth knowing before anyone reads the margin: the Revenue sheet
# records delivery fees only. Order value sits in Orders and is never posted to Revenue,
# so the profit figure above is fees minus all operating costs. Both views are reported.
order_value_total = float(pd.to_numeric(orders["OrderValue"], errors="coerce").sum())
delivery_fee_total = float(pd.to_numeric(orders["DeliveryFee"], errors="coerce").sum())

kpis = {
    "total_orders": total_orders,
    "delivered_orders": delivered,
    "success_rate": round(success_rate, 4),
    "total_revenue_sar": round(total_revenue, 2),
    "total_expenses_sar": round(total_expenses, 2),
    "net_profit_sar": round(net_profit, 2),
    "profit_margin": round(profit_margin, 4),
    "cod_collected_sar": round(cod_collected, 2),
    "cod_pending_sar": round(cod_pending, 2),
    "avg_delivery_minutes": round(avg_delivery, 1),
    "order_value_in_orders_sheet_sar": round(order_value_total, 2),
    "delivery_fees_in_orders_sheet_sar": round(delivery_fee_total, 2),
    "margin_if_order_value_counted_as_revenue": round(
        (order_value_total - total_expenses) / order_value_total, 4
    ) if order_value_total else None,
}

# City ranking by order volume, with each city's success rate.
by_city = (
    orders.assign(delivered=orders["Status"].astype(str).str.lower().eq("delivered"))
    .groupby("City")
    .agg(orders=("OrderID", "count"), delivered=("delivered", "sum"))
    .assign(success_rate=lambda d: (d["delivered"] / d["orders"]).round(3))
    .sort_values("orders", ascending=False)
)
by_city.to_csv(OUT / "city_ranking.csv")

# Driver ranking by delivery success rate, on drivers with a meaningful number of orders.
by_driver = (
    orders.assign(delivered=orders["Status"].astype(str).str.lower().eq("delivered"))
    .groupby("DriverName")
    .agg(orders=("OrderID", "count"), delivered=("delivered", "sum"))
    .assign(success_rate=lambda d: (d["delivered"] / d["orders"]).round(3))
    .query("orders >= 20")
    .sort_values("success_rate", ascending=False)
)
by_driver.to_csv(OUT / "driver_ranking.csv")

# Expense breakdown by category.
by_expense = (
    expenses.groupby("Category")["Amount"].sum().sort_values(ascending=False).round(2)
)
by_expense.to_csv(OUT / "expense_breakdown.csv", header=["amount_sar"])

(OUT / "kpis.json").write_text(json.dumps(kpis, indent=2, ensure_ascii=False), encoding="utf-8")

# Monthly orders and revenue, the two series the dashboard draws.
monthly = (
    orders.assign(month=orders["OrderDate"].dt.to_period("M").astype(str))
    .groupby("month")
    .agg(orders=("OrderID", "count"),
         delivered=("Status", lambda s: (s.astype(str).str.lower() == "delivered").sum()))
)
fig, ax = plt.subplots(figsize=(10, 4), dpi=140)
ax.bar(monthly.index, monthly["orders"], label="Orders", color="#2f6db3")
ax.bar(monthly.index, monthly["delivered"], label="Delivered", color="#2f9e63")
ax.set_title("FASTREACH - monthly orders vs delivered")
ax.set_ylabel("Orders")
ax.legend()
plt.xticks(rotation=45, ha="right")
fig.tight_layout()
fig.savefig(OUT / "monthly_orders.png")
plt.close(fig)

print(json.dumps(kpis, indent=2))
print(f"\ntop cities:\n{by_city.head(5).to_string()}")
print(f"\nexpenses:\n{by_expense.to_string()}")
print("\nNOTE: the Revenue sheet posts delivery fees only, while the Orders sheet holds")
print("order value separately. The margin above is fees minus all operating costs.")
print(f"Counting order value as revenue instead gives a margin of "
      f"{kpis['margin_if_order_value_counted_as_revenue']:.2%} on "
      f"{kpis['order_value_in_orders_sheet_sar']:,.0f} SAR.")
print(f"\nwrote: {OUT}")
