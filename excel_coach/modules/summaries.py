"""Module 3: summarizing a large table.

One flat sales table, a handful of leadership questions. The prompt does
not say "use a pivot table". SUMIFS, pivots, Power Query, dynamic arrays
(UNIQUE + SUMIFS), or GROUPBY all earn full credit.
"""

from __future__ import annotations

import datetime as dt

import pandas as pd

from .base import AnswerSet, Assignment, Criterion, rng_for

MODULE_ID = "M3"
MODULE_TITLE = "Module 3: Summarizing a large table"

COMPANIES = ("Ocotillo Coffee Roasters", "Sun Devil Supply", "Agave Electronics", "Verde Valley Foods")
REGIONS = ("North", "South", "East", "West", "Central")
FIRST = ("Ava", "Mateo", "Priya", "Jordan", "Lena", "Omar", "Grace", "Diego", "Mei", "Sam",
         "Nadia", "Theo", "Rosa", "Ishaan", "Chloe", "Marcus")
LAST = ("Patel", "Nguyen", "Garcia", "Okafor", "Kim", "Silva", "Brooks", "Haddad", "Rossi", "Chen")
PRODUCTS = {
    "Starter Kit": (39.0, 59.0),
    "Pro Bundle": (149.0, 229.0),
    "Refill Pack": (12.0, 22.0),
    "Gift Set": (64.0, 98.0),
    "Subscription": (25.0, 45.0),
    "Accessory": (8.0, 18.0),
}


def generate(seed: int, student_key: str | None = None, scenario: str | None = None) -> Assignment:
    rng = rng_for(seed, student_key)
    company = rng.choice(COMPANIES)
    regions = rng.sample(REGIONS, 4)
    reps = rng.sample([f"{f} {l}" for f in FIRST for l in LAST], 10)
    rep_region = {rep: regions[i % len(regions)] for i, rep in enumerate(reps)}
    products = rng.sample(sorted(PRODUCTS), 5)
    prices = {p: round(rng.uniform(*PRODUCTS[p]), 2) for p in products}
    # A little personality per rep and per month keeps the answers non-obvious.
    rep_skill = {rep: rng.uniform(0.6, 1.6) for rep in reps}
    year = 2026
    first_month = rng.randint(1, 7)
    months = [first_month + i for i in range(6)]
    month_boost = {m: rng.uniform(0.7, 1.4) for m in months}

    rows = []
    n_rows = rng.randint(160, 240)
    for i in range(n_rows):
        rep = rng.choice(reps)
        month = rng.choice(months)
        day = rng.randint(1, 28)
        product = rng.choice(products)
        units = max(1, int(rng.randint(1, 30) * rep_skill[rep] * month_boost[month]))
        rows.append(
            {
                "TxnID": f"T{rng.randint(0, 9)}{10000 + i}",
                "Date": dt.date(year, month, day),
                "Region": rep_region[rep],
                "SalesRep": rep,
                "Product": product,
                "Units": units,
                "UnitPrice": prices[product],
                "Revenue": round(units * prices[product], 2),
            }
        )
    rows.sort(key=lambda r: r["Date"])
    sales = pd.DataFrame(rows)

    by_region = sales.groupby("Region")["Revenue"].sum().round(2)
    by_month = sales.groupby(sales["Date"].map(lambda d: d.month))["Revenue"].sum().round(2)
    by_rep = sales.groupby("SalesRep")["Revenue"].sum().round(2).sort_values(ascending=False)
    top3 = by_rep.head(3)
    best_month = dt.date(year, int(by_month.idxmax()), 1).strftime("%B")

    prompt = f"""### {company}: half-year review

Leadership at **{company}** is meeting on Monday to review the last six months. The
**Sales** sheet has every transaction ({len(sales)} rows). They want answers, not raw data:

1. How much **revenue did each region** bring in? Which region leads?
2. How did **revenue move month by month**? Which month was the best?
3. Who are the **top three sales reps** by revenue?
4. In two or three sentences, what would you tell leadership to focus on next quarter,
   and why? Point to your numbers.

How you summarize the data is completely up to you. Keep the summaries **refreshable**: if
new rows are added or a value is corrected, your answers should be easy to update without
retyping anything.

Submit your finished workbook as an **.xlsx** file.
"""

    rubric = [
        Criterion("region_totals", "Revenue by region", 25,
                  "Each region's total revenue is correct and the leading region is identified."),
        Criterion("monthly", "Month-by-month revenue", 25,
                  "Revenue for each month is correct and the best month is identified."),
        Criterion("top_reps", "Top three reps", 15,
                  "The three highest-revenue reps and their totals are correct."),
        Criterion("live_work", "Refreshable work", 15,
                  "Summaries come from formulas, pivot tables, Power Query or dynamic arrays, "
                  "not typed values. Any valid method earns full credit."),
        Criterion("insight", "Recommendation", 10,
                  "A short recommendation that is actually supported by the student's numbers."),
        Criterion("presentation", "Clarity", 10,
                  "Labels, formatting and layout make the summary easy for leadership to read."),
    ]

    notes = (
        f"Leading region: {by_region.idxmax()} ({by_region.max():,.2f}). Best month: {best_month} "
        f"({by_month.max():,.2f}). Top reps: "
        + "; ".join(f"{rep} ({val:,.2f})" for rep, val in top3.items())
    )

    return Assignment(
        module_id=MODULE_ID,
        module_title=MODULE_TITLE,
        seed=seed,
        student_key=student_key,
        scenario="sales",
        title=f"{company}: half-year sales review",
        prompt_markdown=prompt,
        tables={"Sales": sales},
        answer_sets=[
            AnswerSet("region_totals", "revenue by region", [float(v) for v in by_region.values]),
            AnswerSet("monthly", "revenue by month", [float(v) for v in by_month.values]),
            AnswerSet("top_reps", "top three rep totals", [float(v) for v in top3.values]),
        ],
        rubric=rubric,
        fingerprint_values=sales["TxnID"].tolist(),
        reference_notes=notes,
    )
