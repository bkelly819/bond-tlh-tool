import pandas as pd
pd.set_option("display.width", 200)
pd.set_option("display.max_columns", None)

holdings = pd.read_csv("data/holdings.csv", parse_dates=["maturity", "purchase_date"])

holdings["market_value"] = holdings["par"] * holdings["price"] / 100
holdings["unrealized_gl"] = holdings["market_value"] - holdings["cost_basis"]
holdings["gl_pct"] = holdings["unrealized_gl"] / holdings["cost_basis"]
holdings["weight"] = holdings["market_value"] / holdings["market_value"].sum()

print(holdings[["issuer", "market_value", "unrealized_gl", "gl_pct", "weight"]].round(3))
print(f"Total value: ${holdings['market_value'].sum():,.0f}")
print(f"Total unrealized G/L: ${holdings['unrealized_gl'].sum():,.0f}")

# ---------- Step 2: Maturity buckets and drift vs. the model ----------
AS_OF = pd.Timestamp("2026-12-04")

holdings["years_to_maturity"] = (holdings["maturity"] - AS_OF).dt.days / 365.25

holdings["maturity_bucket"] = pd.cut(
    holdings["years_to_maturity"],
    bins=[0, 3, 7, 100],
    labels=["0-3 yrs", "3-7 yrs", "7+ yrs"],
).astype(str)

model = pd.read_csv("data/model.csv")


def drift_table(dimension):
    actual = holdings.groupby(dimension)["weight"].sum()
    target = model[model["dimension"] == dimension].set_index("category")["target"]
    table = pd.DataFrame({"actual": actual, "target": target}).fillna(0)
    table["drift"] = table["actual"] - table["target"]
    return table


print("\nDrift by maturity bucket:")
print(drift_table("maturity_bucket").round(3))

print("\nDrift by sector:")
print(drift_table("sector").round(3))

# ---------- Step 3: Tax-loss harvesting candidates ----------
MIN_LOSS_DOLLARS = 1000
MIN_LOSS_PCT = 0.02
WASH_SALE_DAYS = 30

holdings["days_held"] = (AS_OF - holdings["purchase_date"]).dt.days

holdings["term"] = "Long-term"
holdings.loc[holdings["days_held"] <= 365, "term"] = "Short-term"

big_loss = (holdings["unrealized_gl"] <= -MIN_LOSS_DOLLARS) & (holdings["gl_pct"] <= -MIN_LOSS_PCT)
recent_buy = holdings["days_held"] <= WASH_SALE_DAYS

candidates = holdings[big_loss & ~recent_buy].sort_values("unrealized_gl")
wash_watch = holdings[(holdings["unrealized_gl"] < 0) & recent_buy]

print("\nTax-loss harvesting candidates:")
print(candidates[["cusip", "issuer", "sector", "maturity_bucket", "unrealized_gl", "gl_pct", "term"]].round(3))
print(f"Total harvestable losses: ${candidates['unrealized_gl'].sum():,.0f}")

print("\nOn hold - bought within 30 days (wash-sale risk):")
print(wash_watch[["cusip", "issuer", "unrealized_gl", "days_held"]])

# ---------- Step 4: Pick a replacement for each harvested bond ----------
DRIFT_LIMIT = 0.05

universe = pd.read_csv("data/universe.csv", parse_dates=["maturity"])
universe["years_to_maturity"] = (universe["maturity"] - AS_OF).dt.days / 365.25
universe["maturity_bucket"] = pd.cut(
    universe["years_to_maturity"],
    bins=[0, 3, 7, 100],
    labels=["0-3 yrs", "3-7 yrs", "7+ yrs"],
).astype(str)


def find_replacement(bond, sector):
    options = universe[
        (universe["sector"] == sector)
        & (universe["maturity_bucket"] == bond["maturity_bucket"])
        & ((universe["issuer"] != bond["issuer"]) | (universe["sector"] == "Treasury"))
    ]
    if options.empty:
        return None
    gap = (options["years_to_maturity"] - bond["years_to_maturity"]).abs()
    return options.loc[gap.idxmin()]


sector_value = holdings.groupby("sector")["market_value"].sum()
sector_target = model[model["dimension"] == "sector"].set_index("category")["target"]

trades = []
for _, bond in candidates.iterrows():
    drift = sector_value / sector_value.sum() - sector_target

    target_sector = bond["sector"]
    if drift[bond["sector"]] > DRIFT_LIMIT:
        target_sector = drift.idxmin()

    best = find_replacement(bond, target_sector)
    if best is None and target_sector != bond["sector"]:
        target_sector = bond["sector"]
        best = find_replacement(bond, target_sector)

    if best is None:
        buy, rating, reason = "No match - review manually", "", ""
    else:
        buy = f"{best['issuer']} {best['coupon']}% {best['maturity']:%Y}"
        rating = best["rating"]
        if target_sector != bond["sector"]:
            reason = f"Rebalance into {target_sector}"
        else:
            reason = "Same sector and maturity"
        sector_value[bond["sector"]] -= bond["market_value"]
        sector_value[target_sector] += bond["market_value"]

    trades.append({
        "sell": f"{bond['issuer']} {bond['coupon']}% {bond['maturity']:%Y}",
        "loss": bond["unrealized_gl"],
        "proceeds": bond["market_value"],
        "buy": buy,
        "rating": rating,
        "reason": reason,
    })

trades = pd.DataFrame(trades)
print("\nProposed trades:")
print(trades)

after = pd.DataFrame({"after": sector_value / sector_value.sum(), "target": sector_target})
after["drift"] = after["after"] - after["target"]
print("\nSector drift after trades:")
print(after.round(3))

# ---------- Step 5: Export everything to an Excel report ----------
from openpyxl.chart import BarChart, Reference

sector_compare = pd.DataFrame({
    "before": drift_table("sector")["actual"],
    "after": after["after"],
    "target": sector_target,
}).round(3)

summary = pd.DataFrame({
    "metric": [
        "As-of date",
        "Portfolio market value",
        "Total unrealized gain/loss",
        "Harvest candidates",
        "Total losses harvested",
        "Bonds on hold (wash-sale risk)",
    ],
    "value": [
        AS_OF.strftime("%Y-%m-%d"),
        round(holdings["market_value"].sum(), 2),
        round(holdings["unrealized_gl"].sum(), 2),
        len(candidates),
        round(candidates["unrealized_gl"].sum(), 2),
        len(wash_watch),
    ],
})

with pd.ExcelWriter("tlh_report.xlsx", engine="openpyxl") as writer:
    summary.to_excel(writer, sheet_name="Summary", index=False)
    sector_compare.to_excel(writer, sheet_name="Summary", startrow=9)
    trades.to_excel(writer, sheet_name="Proposed Trades", index=False)
    candidates.to_excel(writer, sheet_name="Harvest Candidates", index=False)
    wash_watch.to_excel(writer, sheet_name="On Hold", index=False)
    drift_table("maturity_bucket").round(3).to_excel(writer, sheet_name="Maturity Drift")
    holdings.to_excel(writer, sheet_name="Holdings", index=False)

    for sheet in writer.sheets.values():
        for column in sheet.columns:
            longest = max(len(str(cell.value or "")) for cell in column)
            sheet.column_dimensions[column[0].column_letter].width = min(longest + 2, 45)

    chart = BarChart()
    chart.title = "Sector weights: before vs. after trades"
    chart.y_axis.title = "Weight"
    sheet = writer.sheets["Summary"]
    data = Reference(sheet, min_col=2, max_col=4, min_row=10, max_row=13)
    labels = Reference(sheet, min_col=1, min_row=11, max_row=13)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(labels)
    sheet.add_chart(chart, "F2")

print("\nSaved report to tlh_report.xlsx")
