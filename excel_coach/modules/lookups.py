"""Module 2: combining data from two tables.

Students get a transaction table that only has codes, plus a reference table
with the details. They have to bring the two together, then summarize.
The prompt never names a function. VLOOKUP, XLOOKUP, INDEX/MATCH, Power
Query, or a clever SUMPRODUCT are all fair game as long as the numbers are
right and the work stays live.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass

import pandas as pd

from .base import AnswerSet, Assignment, Criterion, rng_for

MODULE_ID = "M2"
MODULE_TITLE = "Module 2: Combining data from two tables"


@dataclass(frozen=True)
class Scenario:
    key: str
    companies: tuple[str, ...]
    team: str
    fact_sheet: str
    fact_id: str
    fact_id_prefix: str
    date_col: str
    key_col: str
    key_prefix: str
    amount_col: str
    amount_range: tuple[float, float]
    amount_is_int: bool
    dim_sheet: str
    name_col: str
    names: tuple[str, ...]
    group_col: str
    groups: tuple[str, ...]
    rate_col: str
    rate_range: tuple[float, float]
    rate_decimals: int
    result_label: str
    group_label: str
    story: str


SCENARIOS: dict[str, Scenario] = {
    "retail": Scenario(
        key="retail",
        companies=("Saguaro Outfitters", "Desert Bloom Home", "Camelback Cycles"),
        team="finance",
        fact_sheet="Orders",
        fact_id="OrderID",
        fact_id_prefix="ORD-",
        date_col="OrderDate",
        key_col="ProductID",
        key_prefix="P",
        amount_col="Quantity",
        amount_range=(1, 24),
        amount_is_int=True,
        dim_sheet="Products",
        name_col="ProductName",
        names=(
            "Trail Backpack", "Insulated Bottle", "Camp Stove", "Rain Shell", "Headlamp",
            "Hiking Poles", "Sleeping Pad", "Dry Bag", "Wool Socks", "Sun Hoodie",
            "Water Filter", "Trail Runners", "Compass", "First Aid Kit", "Bear Canister",
        ),
        group_col="Category",
        groups=("Packs", "Hydration", "Cooking", "Apparel", "Safety"),
        rate_col="UnitPrice",
        rate_range=(9.0, 189.0),
        rate_decimals=2,
        result_label="revenue for every order",
        group_label="total revenue for each product category",
        story=(
            "The **{fact}** sheet lists every order from last quarter, but it only has product "
            "codes. The **{dim}** sheet is the price list."
        ),
    ),
    "hr": Scenario(
        key="hr",
        companies=("Sonoran Health Partners", "Mesa Logistics Group", "Tempe Analytics Co."),
        team="people operations",
        fact_sheet="Employees",
        fact_id="EmployeeID",
        fact_id_prefix="E",
        date_col="HireDate",
        key_col="DeptCode",
        key_prefix="D",
        amount_col="BaseSalary",
        amount_range=(42000, 138000),
        amount_is_int=True,
        dim_sheet="Departments",
        name_col="DeptName",
        names=(
            "Payroll", "Recruiting", "Data Science", "Customer Care", "Field Ops",
            "Procurement", "Legal", "Brand", "Platform", "Security", "Training", "Facilities",
        ),
        group_col="Division",
        groups=("Corporate", "Technology", "Operations", "Growth"),
        rate_col="BonusRate",
        rate_range=(0.03, 0.15),
        rate_decimals=3,
        result_label="year-end bonus for every employee",
        group_label="total bonus cost for each division",
        story=(
            "The **{fact}** sheet lists every employee and their department code. The "
            "**{dim}** sheet holds each department's bonus rate for this year."
        ),
    ),
    "logistics": Scenario(
        key="logistics",
        companies=("Copper State Freight", "Gila River Shipping", "Red Rock Couriers"),
        team="billing",
        fact_sheet="Shipments",
        fact_id="ShipmentID",
        fact_id_prefix="SH",
        date_col="ShipDate",
        key_col="ZoneCode",
        key_prefix="Z",
        amount_col="WeightKg",
        amount_range=(0.5, 480.0),
        amount_is_int=False,
        dim_sheet="Zones",
        name_col="ZoneName",
        names=(
            "Phoenix Metro", "Tucson Basin", "Flagstaff High Country", "Yuma Valley",
            "Las Vegas Corridor", "Albuquerque Hub", "El Paso Border", "San Diego Coast",
            "Inland Empire", "Salt Lake Front", "Denver Range", "Prescott Hills",
        ),
        group_col="Region",
        groups=("Arizona", "Southwest", "West Coast", "Mountain"),
        rate_col="RatePerKg",
        rate_range=(0.85, 6.5),
        rate_decimals=2,
        result_label="shipping charge for every shipment",
        group_label="total charges for each region",
        story=(
            "The **{fact}** sheet lists last month's shipments with only a zone code. The "
            "**{dim}** sheet is the rate card."
        ),
    ),
}


def _round(value: float, decimals: int = 2) -> float:
    return float(round(value + 0.0, decimals))


def generate(seed: int, student_key: str | None = None, scenario: str | None = None) -> Assignment:
    rng = rng_for(seed, student_key)
    sc = SCENARIOS[scenario] if scenario else SCENARIOS[rng.choice(sorted(SCENARIOS))]
    company = rng.choice(sc.companies)

    # Reference (lookup) table. Shuffled so nobody can rely on sorted order.
    n_dim = rng.randint(9, min(len(sc.names), 14))
    names = rng.sample(list(sc.names), n_dim)
    codes = [f"{sc.key_prefix}{n:03d}" for n in rng.sample(range(100, 999), n_dim + 3)]
    dim_codes, orphan_codes = codes[:n_dim], codes[n_dim:]
    groups = list(sc.groups)
    dim_rows = []
    for i, (code, name) in enumerate(zip(dim_codes, names)):
        group = groups[i % len(groups)] if i < len(groups) else rng.choice(groups)
        rate = _round(rng.uniform(*sc.rate_range), sc.rate_decimals)
        dim_rows.append({sc.key_col: code, sc.name_col: name, sc.group_col: group, sc.rate_col: rate})
    rng.shuffle(dim_rows)
    dim = pd.DataFrame(dim_rows)

    # Transaction table. A few rows point at codes missing from the reference table.
    n_fact = rng.randint(55, 85)
    n_orphan_rows = rng.randint(3, 5)
    orphan_used = orphan_codes[: rng.randint(2, 3)]
    start = dt.date(2026, rng.randint(1, 9), 1)
    id_base = rng.randint(1000, 8000)
    fact_rows = []
    orphan_positions = set(rng.sample(range(n_fact), n_orphan_rows))
    for i in range(n_fact):
        code = rng.choice(orphan_used) if i in orphan_positions else rng.choice(dim_codes)
        lo, hi = sc.amount_range
        amount = rng.randint(int(lo), int(hi)) if sc.amount_is_int else _round(rng.uniform(lo, hi), 1)
        if sc.key == "hr":
            amount = int(round(amount, -2))
        fact_rows.append(
            {
                sc.fact_id: f"{sc.fact_id_prefix}{id_base + i}",
                sc.date_col: start + dt.timedelta(days=rng.randint(0, 88)),
                sc.key_col: code,
                sc.amount_col: amount,
            }
        )
    fact = pd.DataFrame(fact_rows)

    # Reference answers.
    rates = dim.set_index(sc.key_col)[sc.rate_col]
    group_of = dim.set_index(sc.key_col)[sc.group_col]
    matched = fact[fact[sc.key_col].isin(rates.index)]
    per_row = [_round(r[sc.amount_col] * rates[r[sc.key_col]]) for _, r in matched.iterrows()]
    totals = (
        matched.assign(_v=[_round(r[sc.amount_col] * rates[r[sc.key_col]]) for _, r in matched.iterrows()])
        .assign(_g=matched[sc.key_col].map(group_of))
        .groupby("_g")["_v"]
        .sum()
        .round(2)
    )
    top_group = str(totals.idxmax())
    orphan_ids = fact.loc[~fact[sc.key_col].isin(rates.index), sc.fact_id].tolist()

    prompt = f"""### {company}: {sc.team} request

You just joined the {sc.team} team at **{company}**. {sc.story.format(fact=sc.fact_sheet, dim=sc.dim_sheet)}

Your manager needs three things by end of day:

1. The **{sc.result_label}**.
2. The **{sc.group_label}**, and a clear call-out of which one is the largest.
3. A few rows reference codes that are not in the {sc.dim_sheet} sheet. Make sure those are
   clearly flagged so they do not quietly break or distort your numbers.

How you build it is up to you. Two ground rules:

- Keep the work **live**. If someone fixes a rate in the {sc.dim_sheet} sheet next week, your
  numbers should update on their own.
- Label things so your manager can read the answer without asking you to explain it.

Submit your finished workbook as an **.xlsx** file.
"""

    rubric = [
        Criterion("row_results", "Row-level results", 35,
                  f"The {sc.result_label} is correct for the rows that have a match."),
        Criterion("summary", "Summary and call-out", 25,
                  f"The {sc.group_label} is correct and the largest one is clearly identified."),
        Criterion("missing_keys", "Unmatched codes handled", 15,
                  "Rows with unknown codes are flagged or labeled, not left as raw errors, "
                  "and they do not corrupt the totals."),
        Criterion("live_work", "Live, traceable work", 15,
                  "Results come from formulas or other refreshable tools (lookups, pivots, "
                  "Power Query), not typed or pasted values. Any valid method earns full credit."),
        Criterion("presentation", "Clarity", 10,
                  "Headers, labels and layout make the answer easy for a manager to read."),
    ]

    notes = (
        f"Scenario: {sc.key}. Result per row = {sc.amount_col} x {sc.rate_col} looked up by "
        f"{sc.key_col}. Largest {sc.group_col.lower()}: {top_group} ({totals.max():,.2f}). "
        f"Unmatched codes: {', '.join(orphan_used)} on rows {', '.join(orphan_ids)}."
    )

    return Assignment(
        module_id=MODULE_ID,
        module_title=MODULE_TITLE,
        seed=seed,
        student_key=student_key,
        scenario=sc.key,
        title=f"{company}: {sc.result_label}",
        prompt_markdown=prompt,
        tables={sc.fact_sheet: fact, sc.dim_sheet: dim},
        answer_sets=[
            AnswerSet("row_results", f"{sc.result_label} (matched rows)", per_row),
            AnswerSet("summary", sc.group_label, [float(v) for v in totals.values]),
        ],
        rubric=rubric,
        orphan_keys=orphan_ids,
        fingerprint_values=fact[sc.fact_id].tolist(),
        reference_notes=notes,
    )
