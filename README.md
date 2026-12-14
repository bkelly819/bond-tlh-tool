# Fixed Income SMA Tax-Loss Harvesting & Rebalancing Tool

A Python tool that automates year-end tax-loss harvesting for a fixed income separately managed account (SMA). It finds bonds with meaningful unrealized losses, screens out wash-sale risk, picks a comparable replacement for each sale from an approved buy list, and uses those trades to bring the portfolio back in line with its target model.

Built by Brandon Kelly.

## Why I built it

Year-end tax-loss harvesting is usually done account by account in spreadsheets. The decisions follow consistent rules (how big a loss is worth harvesting, what counts as a comparable replacement, how far a portfolio can drift from its model), so the process can be automated, made repeatable, and scaled across many accounts.

## What it does

1. **Loads the portfolio** and calculates market value, unrealized gain/loss, and weight for every bond.
2. **Measures drift** against the target model by maturity bucket (0-3, 3-7, 7+ years) and by sector (Treasury, Muni, Corporate).
3. **Finds harvesting candidates** using adjustable thresholds (at least $1,000 and 2% below cost), flags short-term vs. long-term holdings, and puts recent purchases on hold under a simplified 30-day wash-sale check.
4. **Picks a replacement for each sale** from the approved universe:
   - same maturity bucket, to keep interest-rate risk (duration) similar
   - different issuer, so the replacement is not substantially identical (Treasuries qualify with a different coupon and maturity)
   - the closest maturity among the matches
   - if the bond's sector is more than 5% overweight, the proceeds go to the most underweight sector instead, so one trade harvests the loss and fixes the drift
   - drift is recalculated after every trade, so the tool does not overcorrect
5. **Exports an Excel report** with a summary, proposed trades, harvest candidates, holds, drift tables, holdings, and a before/after sector chart.

## Sample results

On the included sample portfolio (15 bonds, about $826K, as of 2026-12-04):

| Result | Value |
|---|---|
| Bonds with unrealized losses | 12 of 15 |
| Harvest candidates | 11 bonds |
| Losses harvested | about $47,800 |
| Held for wash-sale risk | 1 bond (bought 16 days earlier) |
| Muni weight | 29.0% before, **40.0% after** (target 40%) |
| Treasury weight | 37.7% before, 26.7% after (target 30%) |

The largest trade sells a 2032 Treasury down $10,100 and buys a muni. Treasuries were overweight and munis underweight, so that single trade books the biggest loss and brings munis exactly to target.

## How to run it

Requires Python 3.10 or newer.

```bash
cd bond-tlh-tool
pip install -r requirements.txt
python tlh_tool.py
```

The results print to the terminal, and `tlh_report.xlsx` is created in the project folder.

## Project structure

```
bond-tlh-tool/
├── tlh_tool.py          # the tool (steps 1-5)
├── requirements.txt     # pandas, openpyxl
└── data/
    ├── holdings.csv     # client portfolio: bonds, cost basis, prices, purchase dates
    ├── model.csv        # target weights by maturity bucket and sector
    └── universe.csv     # approved bonds available to buy
```

## Settings you can change

At the top of each step in `tlh_tool.py`:

| Setting | Default | Meaning |
|---|---|---|
| `AS_OF` | 2026-12-04 | Date the analysis is run as of |
| `MIN_LOSS_DOLLARS` | 1000 | Minimum dollar loss worth harvesting |
| `MIN_LOSS_PCT` | 0.02 | Minimum percentage loss worth harvesting |
| `WASH_SALE_DAYS` | 30 | Recent purchases inside this window are held |
| `DRIFT_LIMIT` | 0.05 | Sector overweight that triggers rebalancing into another sector |

## Limitations and next steps

- **Simplified wash-sale check.** It flags recent purchases. A production system would track every tax lot and every purchase within 30 days before and after a sale, across all of a client's accounts.
- **No credit-quality constraint yet.** A few swaps step down in rating (for example AAA Treasury to A+ muni). Next step: limit how many notches a replacement can drop.
- **No position limits.** The same replacement bond can be chosen more than once. Next step: cap how much of any one bond the portfolio buys.
- **No transaction costs or client tax rate.** Next step: net the tax benefit against estimated bid-ask costs, and check whether munis suit the client's bracket.
- **One account at a time.** The same logic could run across many accounts from a holdings file or a portfolio management system.

## Data

All data is **made-up sample data** (identifiers like `SAMPLE01` and `U01`), created to be realistic for illustration. It contains no real client information.

## Disclaimer

This is a personal educational project. It is not investment, tax, or legal advice, and its output is not a recommendation to buy or sell any security.
