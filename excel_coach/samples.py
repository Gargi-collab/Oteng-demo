"""Fake student submissions for demos and tests.

Each sample is built the way a real student might build it, then saved with
the calculated values filled in, just like Excel does when you hit Save. That
lets the grader read results without needing Excel installed.
"""

from __future__ import annotations

import io
import re
import zipfile
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.styles import Font

from .modules.base import Assignment

Cached = dict[tuple[str, str], object]


def _write_data(wb: Workbook, assignment: Assignment) -> None:
    for name, df in assignment.tables.items():
        ws = wb.create_sheet(name)
        ws.append(list(df.columns))
        for rec in df.itertuples(index=False):
            ws.append(list(rec))


def _save_with_cache(wb: Workbook, cached: Cached) -> bytes:
    """Save, then fill in each formula's result the way Excel stores it."""
    buf = io.BytesIO()
    wb.save(buf)
    sheet_files = {ws.title: f"xl/worksheets/sheet{i}.xml" for i, ws in enumerate(wb.worksheets, start=1)}
    by_file: dict[str, dict[str, object]] = {}
    for (sheet, coord), value in cached.items():
        by_file.setdefault(sheet_files[sheet], {})[coord] = value

    src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            content = src.read(item)
            if item.filename in by_file:
                values = by_file[item.filename]

                def patch(m: re.Match) -> str:
                    coord, formula = m.group(1), m.group(3)
                    if coord not in values:
                        return m.group(0)
                    v = values[coord]
                    if isinstance(v, str) and v.startswith("#"):
                        return f'<c r="{coord}" t="e"><f>{formula}</f><v>{escape(v)}</v></c>'
                    if isinstance(v, str):
                        return f'<c r="{coord}" t="str"><f>{formula}</f><v>{escape(v)}</v></c>'
                    return f'<c r="{coord}"><f>{formula}</f><v>{v}</v></c>'

                content = re.sub(rb'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?</c>'.decode(),
                                 patch, content.decode()).encode()
            dst.writestr(item, content)
    return out.getvalue()


def _lookup_parts(a: Assignment):
    (fact_name, fact), (dim_name, dim) = list(a.tables.items())
    fid, fdate, fkey, famount = fact.columns
    dkey, dname, dgroup, drate = dim.columns
    rates = dict(zip(dim[dkey], dim[drate]))
    groups = dict(zip(dim[dkey], dim[dgroup]))
    return fact_name, fact, dim_name, dim, (fkey, famount), rates, groups


def lookup_submission(a: Assignment, style: str) -> bytes:
    """Module 2 submission in one of several styles.

    vlookup   - VLOOKUP + IFERROR, SUMIFS summary. Strong work.
    xlookup   - XLOOKUP with a not-found message. Strong work.
    indexmatch- INDEX/MATCH with no error handling, so #N/A shows up.
    pasted    - correct numbers typed in as values. No formulas.
    wrongmath - forgot to multiply by the amount column.
    """
    fact_name, fact, dim_name, dim, (fkey, famount), rates, groups = _lookup_parts(a)
    wb = Workbook()
    wb.remove(wb.active)
    _write_data(wb, a)
    ws = wb[fact_name]
    n_fact, n_dim = len(fact) + 1, len(dim) + 1
    rng = f"'{dim_name}'!$A$2:$D${n_dim}"
    keys_rng, grp_rng, rate_rng = (f"'{dim_name}'!$A$2:$A${n_dim}", f"'{dim_name}'!$C$2:$C${n_dim}",
                                   f"'{dim_name}'!$D$2:$D${n_dim}")
    cached: Cached = {}
    ws["E1"], ws["F1"], ws["G1"] = "Rate", "Result", "Group"
    for c in ("E1", "F1", "G1"):
        ws[c].font = Font(bold=True)
    group_totals: dict[str, float] = {}
    for r, rec in enumerate(fact.itertuples(index=False), start=2):
        key, amount = getattr(rec, fkey), getattr(rec, famount)
        known = key in rates
        rate = rates.get(key)
        value = round(amount * rate, 2) if known else None
        if known:
            group_totals[groups[key]] = group_totals.get(groups[key], 0) + value
        if style == "vlookup":
            ws[f"E{r}"] = f'=IFERROR(VLOOKUP(C{r},{rng},4,FALSE),"Not found")'
            ws[f"F{r}"] = f'=IF(ISNUMBER(E{r}),ROUND(D{r}*E{r},2),"Not found")'
            ws[f"G{r}"] = f'=IFERROR(VLOOKUP(C{r},{rng},3,FALSE),"Not found")'
            cached[(fact_name, f"E{r}")] = rate if known else "Not found"
            cached[(fact_name, f"F{r}")] = value if known else "Not found"
            cached[(fact_name, f"G{r}")] = groups[key] if known else "Not found"
        elif style == "xlookup":
            ws[f"E{r}"] = f'=XLOOKUP(C{r},{keys_rng},{rate_rng},"Missing code")'
            ws[f"F{r}"] = f'=IF(E{r}="Missing code","Missing code",D{r}*E{r})'
            ws[f"G{r}"] = f'=XLOOKUP(C{r},{keys_rng},{grp_rng},"Missing code")'
            cached[(fact_name, f"E{r}")] = rate if known else "Missing code"
            cached[(fact_name, f"F{r}")] = round(amount * rate, 6) if known else "Missing code"
            cached[(fact_name, f"G{r}")] = groups[key] if known else "Missing code"
        elif style == "indexmatch":
            ws[f"E{r}"] = f"=INDEX({rate_rng},MATCH(C{r},{keys_rng},0))"
            ws[f"F{r}"] = f"=D{r}*E{r}"
            ws[f"G{r}"] = f"=INDEX({grp_rng},MATCH(C{r},{keys_rng},0))"
            for col, v in (("E", rate), ("F", round(amount * rate, 6) if known else None),
                           ("G", groups.get(key))):
                cached[(fact_name, f"{col}{r}")] = v if known else "#N/A"
        elif style == "pasted":
            ws[f"E{r}"] = rate if known else "?"
            ws[f"F{r}"] = value if known else "?"
            ws[f"G{r}"] = groups[key] if known else "?"
        elif style == "wrongmath":
            ws[f"E{r}"] = f'=IFERROR(VLOOKUP(C{r},{rng},4,FALSE),0)'
            ws[f"F{r}"] = f"=E{r}"
            ws[f"G{r}"] = f'=IFERROR(VLOOKUP(C{r},{rng},3,FALSE),"")'
            cached[(fact_name, f"E{r}")] = rate if known else 0
            cached[(fact_name, f"F{r}")] = rate if known else 0
            cached[(fact_name, f"G{r}")] = groups[key] if known else ""
        else:
            raise ValueError(style)

    summary = wb.create_sheet("Summary", 0)
    summary["A1"], summary["B1"] = "Group", "Total"
    summary["A1"].font = summary["B1"].font = Font(bold=True)
    ordered = sorted(set(groups.values()))
    for i, g in enumerate(ordered, start=2):
        summary[f"A{i}"] = g
        total = round(group_totals.get(g, 0), 2)
        if style == "pasted":
            summary[f"B{i}"] = total
            continue
        summary[f"B{i}"] = f"=SUMIFS('{fact_name}'!$F$2:$F${n_fact},'{fact_name}'!$G$2:$G${n_fact},A{i})"
        if style == "wrongmath":
            total = round(sum(rates[k] for k in fact[fkey] if k in rates and groups[k] == g), 2)
        cached[("Summary", f"B{i}")] = total
    last = len(ordered) + 1
    summary[f"A{last + 2}"] = "Largest"
    if style != "pasted":
        summary[f"B{last + 2}"] = f"=INDEX(A2:A{last},MATCH(MAX(B2:B{last}),B2:B{last},0))"
        best = max(ordered, key=lambda g: group_totals.get(g, 0))
        cached[("Summary", f"B{last + 2}")] = best
    else:
        summary[f"B{last + 2}"] = max(ordered, key=lambda g: group_totals.get(g, 0))
    if style == "vlookup":
        summary[f"A{last + 4}"] = "Rows with codes not on the reference sheet are marked 'Not found' and left out of totals."
    return _save_with_cache(wb, cached)


def summary_submission(a: Assignment, style: str = "sumifs") -> bytes:
    """Module 3 submission using a helper Month column and SUMIFS, or pasted values."""
    sales = a.tables["Sales"]
    wb = Workbook()
    wb.remove(wb.active)
    _write_data(wb, a)
    ws = wb["Sales"]
    cached: Cached = {}
    n = len(sales) + 1
    ws["I1"] = "Month"
    for r, d in enumerate(sales["Date"], start=2):
        ws[f"I{r}"] = f"=MONTH(B{r})"
        cached[("Sales", f"I{r}")] = d.month
    out = wb.create_sheet("Dashboard", 0)
    out["A1"] = "Revenue by region"
    row = 2
    for region, total in sales.groupby("Region")["Revenue"].sum().round(2).items():
        out[f"A{row}"] = region
        if style == "pasted":
            out[f"B{row}"] = total
        else:
            out[f"B{row}"] = f"=SUMIFS(Sales!$H$2:$H${n},Sales!$C$2:$C${n},A{row})"
            cached[("Dashboard", f"B{row}")] = total
        row += 1
    row += 1
    out[f"A{row}"] = "Revenue by month"
    row += 1
    for month, total in sales.groupby(sales["Date"].map(lambda d: d.month))["Revenue"].sum().round(2).items():
        out[f"A{row}"] = month
        if style == "pasted":
            out[f"B{row}"] = total
        else:
            out[f"B{row}"] = f"=SUMIFS(Sales!$H$2:$H${n},Sales!$I$2:$I${n},A{row})"
            cached[("Dashboard", f"B{row}")] = total
        row += 1
    row += 1
    out[f"A{row}"] = "Top reps"
    row += 1
    for rep, total in sales.groupby("SalesRep")["Revenue"].sum().round(2).nlargest(3).items():
        out[f"A{row}"] = rep
        if style == "pasted":
            out[f"B{row}"] = total
        else:
            out[f"B{row}"] = f"=SUMIFS(Sales!$H$2:$H${n},Sales!$D$2:$D${n},A{row})"
            cached[("Dashboard", f"B{row}")] = total
        row += 1
    out[f"A{row + 1}"] = ("Recommendation: our leading region and best month show where demand is strongest, so "
                          "next quarter we should shift promotion budget toward them and coach the lower reps.")
    return _save_with_cache(wb, cached)


def demo_class_zip(a: Assignment, personalized_builder=None) -> bytes:
    """A zip that looks like a class export: five workbooks and one wrong file type."""
    styles = {"asu1001": "vlookup", "asu1002": "xlookup", "asu1003": "indexmatch",
              "asu1004": "pasted", "asu1005": "wrongmath"}
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for student, style in styles.items():
            assignment = personalized_builder(student) if personalized_builder else a
            zf.writestr(f"submissions/{student}_{style}.xlsx", lookup_submission(assignment, style))
        csv_source = personalized_builder("asu1006") if personalized_builder else a
        zf.writestr("submissions/asu1006_homework.csv", next(iter(csv_source.tables.values())).to_csv(index=False))
    return buf.getvalue()
