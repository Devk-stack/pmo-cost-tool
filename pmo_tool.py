"""PMO cost tool: combine cost files, remove duplicates, add lookups, forecast.

Reads   input/costs/*.xlsx|csv and input/lookups/*.xlsx
Writes  output/PMO report.xlsx, output/Removed rows.csv and output/powerbi/*.csv
Usage:  python pmo_tool.py [input folder] [output folder]
"""
import hashlib
import math
import os
import re
import sys
import time
from collections import Counter
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

import make_dashboard

AVERAGE_MONTHS = 3          # the forecast uses the average of this many latest months
OUT_NAME = "PMO report.xlsx"
LIST_LIMIT = 20_000         # most rows listed on one report sheet, so the report stays quick to open
UNMAPPED = "(Unmapped)"

# Column names each file may use. Add a department's own wording here (lower case).
COLUMNS = {
    "company": ["company code", "co code", "company"],
    "doc": ["document no", "document number", "doc no"],
    "line": ["line", "line item", "item"],
    "date": ["posting date", "cost date", "date"],
    "wbs": ["wbs element", "wbs code", "wbs"],
    "vendor": ["vendor", "vendor no", "vendor number"],
    "po": ["po number", "po", "po no", "purchase order"],
    "ppa": ["ppa ref", "ppa"],
    "amount": ["amount", "cost", "amount in local currency"],
    "text": ["description", "notes", "text"],
    "currency": ["currency"],
}
REQUIRED = ["date", "wbs", "amount"]


class InputError(Exception):
    """A problem the user has to fix in the input files."""


# ---------- reading ----------
def text(v):
    if v is None or (isinstance(v, float) and math.isnan(v)) or v is pd.NaT:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def code(v):
    return text(v).upper().lstrip("0")


def po_code(v):
    return re.sub(r"^PO", "", re.sub(r"[^A-Z0-9]", "", text(v).upper())).lstrip("0")


def amount(v):
    """Number, or None if unreadable. Handles 1,234.50 / (500) / SAP's 500-."""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return round(float(v), 2) if math.isfinite(v) else None
    s = text(v).replace("$", "").replace(" ", "")
    neg = s.startswith("(") and s.endswith(")") or s.endswith("-")
    s = s.strip("()").rstrip("-")
    if not re.fullmatch(r"-?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?", s):
        return None
    return round(float(s.replace(",", "")) * (-1 if neg else 1), 2)


def day(v):
    """Date, or None. 03/04/2026 is refused on purpose: it could be March or April."""
    if isinstance(v, datetime) and not pd.isna(v):
        return v.date()
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d.%m.%Y"):
        try:
            return datetime.strptime(text(v), fmt).date()
        except ValueError:
            pass
    return None


def files_in(folder):
    return sorted(p for p in Path(folder).glob("*") if p.suffix.lower() in (".xlsx", ".csv")
                  and not p.name.startswith(("~$", ".")))


def read(path):
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
    return pd.read_excel(path, dtype=object, engine="calamine", keep_default_na=False)


def convert(col, func):
    """Apply func once per distinct value. Much faster than once per row."""
    values = pd.unique(col)
    return col.map(dict(zip(values, map(func, values))))


def load_costs(folder):
    paths = files_in(folder)
    if not paths:
        raise InputError(f"No cost files found in {folder}")
    parts, currencies = [], set()
    for path in paths:
        src = read(path)
        found = {}
        for col in src.columns:
            for field, names in COLUMNS.items():
                if text(col).lower() in names:
                    if field in found:
                        raise InputError(f"{path.name}: '{found[field]}' and '{col}' both look like {field}")
                    found[field] = col
        missing = [f for f in REQUIRED if f not in found]
        if missing:
            raise InputError(f"{path.name}: no column for {', '.join(missing)}. Columns are: "
                             + ", ".join(map(str, src.columns)))
        get = lambda f: src[found[f]] if f in found else pd.Series("", index=src.index, dtype=object)
        df = pd.DataFrame({"file": path.name, "row": src.index + 2})
        for f in ("company", "doc", "line", "vendor"):
            df[f] = convert(get(f), code)
        df["wbs"] = convert(get("wbs"), lambda v: text(v).upper())
        df["po"] = convert(get("po"), po_code)
        df["ppa"], df["text"] = convert(get("ppa"), text), convert(get("text"), text)
        df["date"] = pd.to_datetime(convert(get("date"), day), errors="coerce").astype("datetime64[ns]")
        df["amount"] = pd.Series([amount(v) for v in get("amount")], index=df.index, dtype="float64")
        df["raw_date"], df["raw_amount"] = get("date"), get("amount")
        currencies |= {c.upper() for c in convert(get("currency"), text).unique() if c}
        blank = df["date"].isna() & df["amount"].isna()
        for f in ("company", "doc", "line", "wbs", "vendor", "po", "ppa", "text"):
            blank &= df[f] == ""
        blank &= df["raw_date"].map(text).eq("") & df["raw_amount"].map(text).eq("") if blank.any() else False
        parts.append(df[~blank])
    if len(currencies) > 1:
        raise InputError("The files mix currencies (" + ", ".join(sorted(currencies))
                         + "). Convert them to one currency first.")
    return pd.concat(parts, ignore_index=True)


def load_lookup(paths, key, norm=code):
    """{code: row}. Stops if a code is listed twice with different details."""
    out = {}
    for path in paths:
        if not path.exists():
            raise InputError(f"Missing lookup file: {path.name}")
        df = read(path)
        if key not in df.columns:
            raise InputError(f"{path.name}: needs a '{key}' column")
        for rec in df.to_dict("records"):
            k = norm(rec[key])
            if not k:
                continue
            rec = {c: (v if isinstance(v, (int, float, datetime)) and not pd.isna(v) else text(v))
                   for c, v in rec.items() if c != key}
            if k in out and out[k] != rec:
                raise InputError(f"{path.name}: {k} is listed twice with different details")
            out[k] = rec
    return out


def load_lookups(folder):
    folder = Path(folder)
    wbs_files = [p for p in files_in(folder) if p.name.upper().startswith("WBS")]
    if not wbs_files:
        raise InputError(f"No WBS lookup files (WBS-....xlsx) found in {folder}")
    return {"wbs": load_lookup(wbs_files, "WBS", lambda v: text(v).upper()),
            "company": load_lookup([folder / "Company codes.xlsx"], "Company Code"),
            "vendor": load_lookup([folder / "Vendor List.xlsx"], "Vendor No"),
            "projects": load_lookup([folder / "Projects.xlsx"], "Project", text)}


# ---------- rules ----------
def classify(df, look, decisions, today=None):
    """Sets status on every row: Clean, Removed or Review. Nothing is dropped."""
    df = df.reset_index(drop=True)
    today = pd.Timestamp(today or date.today())
    detail = lambda kind, col, key: convert(df[key], lambda k: look[kind].get(k, {}).get(col, ""))
    df["project"] = detail("wbs", "Project", "wbs").replace("", UNMAPPED)
    df["wbs_name"] = detail("wbs", "WBS Name", "wbs")
    df["category"] = detail("wbs", "Category", "wbs").replace("", UNMAPPED)
    df["company_name"], df["site"] = detail("company", "Company Name", "company"), detail("company", "Site", "company")
    df["vendor_name"] = detail("vendor", "Vendor Name", "vendor")
    df["status"], df["reasons"], df["match"], df["decision"], df["id"] = "Clean", "", "", "", ""

    def flag(mask, reason, other=None):
        old = df.loc[mask, "reasons"]
        df.loc[mask, "reasons"] = (old + "; ").where(old != "", "") + reason
        if other is not None:
            df.loc[mask, "match"] = where(other[mask])

    def where(rows):
        rows = rows.astype(int)
        return (df["file"].reindex(rows).to_numpy() + " row " + df["row"].reindex(rows).astype(str).to_numpy())

    def remove(mask, reason, other):
        df.loc[mask, ["status", "reasons"]] = ["Removed", reason]
        df.loc[mask, "match"] = where(other[mask])

    def first_row(mask, keys):
        """For each row in mask, the number of the first row sharing its keys."""
        part = df.loc[mask, keys]
        return part.assign(n=part.index).groupby(keys, sort=False, dropna=False)["n"].transform("first").reindex(df.index)

    def lookup_row(mask, among, keys):
        """For each row in mask, the number of the first row in among with the same keys (or missing)."""
        right = df.loc[among, keys].drop_duplicates(keys)
        right["n"] = right.index
        left = df.loc[mask, keys]
        return pd.Series(left.merge(right, on=keys, how="left")["n"].to_numpy(), index=left.index).reindex(df.index)

    known = lambda kind, key: df[key].isin(look[kind].keys())
    has_doc, has_po = df["doc"] != "", df["po"] != ""
    has_date, has_amount = df["date"].notna(), df["amount"].notna()
    flag(~has_amount, "Unreadable amount")
    flag(~has_date, "Unreadable date")
    flag(df["date"] > today, "Date is in the future")
    flag(~known("wbs", "wbs") | ((df["company"] != "") & ~known("company", "company"))
         | ((df["vendor"] != "") & ~known("vendor", "vendor")), "Code not in lookup")
    flag(~has_doc & ~has_po, "No document or PO number")

    # 1. SAP rows: company + document + line + year identifies one cost.
    df["year"], df["month"] = df["date"].dt.year.fillna(0).astype(int), df["date"].dt.month.fillna(0).astype(int)
    first = first_row(has_doc, ["company", "doc", "line", "year"])
    again = has_doc & (first != df.index)
    pairs = df[again]
    same = pd.Series(False, index=df.index)
    if len(pairs):
        a, b = pairs.reset_index(drop=True), df.loc[first[again].astype(int)].reset_index(drop=True)
        eq = (a["amount"] == b["amount"]) | (a["amount"].isna() & b["amount"].isna()
                                             & (a["raw_amount"].map(text) == b["raw_amount"].map(text)))
        eq &= (a["date"] == b["date"]) | (a["date"].isna() & b["date"].isna())
        for c in ("wbs", "vendor", "po"):
            eq &= a[c] == b[c]
        same.loc[pairs.index] = eq.to_numpy()
    remove(same, "Same SAP document line", first)
    flag(again & ~same, "Same SAP document line, details differ", first)

    # 2. Department rows have no SAP number, so compare on PO + WBS + vendor + date + amount.
    key, month = ["po", "wbs", "vendor", "date", "amount"], ["po", "wbs", "year", "month"]
    sap = has_doc & has_po & has_date & (df["status"] == "Clean") & (df["reasons"] == "")
    dept = ~has_doc & has_po & has_date & has_amount
    if dept.any():
        in_sap = lookup_row(dept, sap, key)
        remove(in_sap.notna(), "Already in SAP", in_sap)
        dept &= in_sap.isna()
        first = first_row(dept, ["file"] + key)
        again = dept & (first != df.index)
        remove(again, "Repeated in the same file", first)
        dept &= ~again
        near = lookup_row(dept, sap, month)
        near = near.fillna(first_row(dept, month))
        near = near.where(near != df.index)
        hit = dept & near.notna()
        other = near[hit].astype(int)
        across = pd.Series(False, index=df.index)
        across.loc[hit] = (df["file"].reindex(other).to_numpy() != df.loc[hit, "file"].to_numpy()) \
            & (df["doc"].reindex(other).to_numpy() == "")
        flag(hit & across, "Same PO in two department files", near)
        flag(hit & ~across, "Same PO, WBS and month, details differ", near)

    # 3. Apply decisions typed into the previous report.
    flagged = df.index[(df["status"] == "Clean") & (df["reasons"] != "")]
    parts = df.loc[flagged, ["file", "company", "doc", "line", "raw_date", "wbs", "vendor", "po", "raw_amount", "text"]]
    seen, ids = Counter(), []
    for vals in parts.itertuples(index=False):
        content = "|".join(map(text, vals))
        seen[content] += 1
        # The R stops spreadsheets from reading an ID as a number.
        ids.append("R" + hashlib.sha1(f"{content}|{seen[content]}".encode()).hexdigest()[:12])
    df.loc[flagged, "id"] = ids
    df.loc[flagged, "status"] = "Review"
    df.loc[flagged, "decision"] = [decisions.get(i, "") for i in ids]
    df.loc[df["decision"] == "Remove", "status"] = "Removed"
    df.loc[(df["decision"] == "Keep") & has_amount & has_date, "status"] = "Clean"
    return df


def read_decisions(path):
    if not path.exists():
        return {}
    try:
        wb = load_workbook(path, read_only=True)
        data = list(wb["Needs review"].iter_rows(min_row=4, values_only=True))
        wb.close()
        head = list(data[0])
        i, d = head.index("Row ID"), head.index("Decision")
    except Exception as e:
        raise InputError(f"Could not read your decisions from {path}, so nothing was overwritten ({e})")
    out = {}
    for row in data[1:]:
        choice = text(row[d]).capitalize()
        if choice and choice not in ("Keep", "Remove"):
            raise InputError(f"Needs review: '{row[d]}' is not a valid decision. Use Keep or Remove.")
        if row[i] and choice:
            out[row[i]] = choice
    return out


# ---------- forecast ----------
def add_months(d, n):
    m = d.year * 12 + d.month - 1 + n
    return date(m // 12, m % 12 + 1, 1)


def forecast(clean, projects):
    latest = clean["date"].max().date().replace(day=1)
    start = pd.Timestamp(add_months(latest, 1 - AVERAGE_MONTHS))
    spent = clean.groupby("project")["amount"].sum().to_dict()
    recent = clean[clean["date"] >= start].groupby("project")["amount"].sum().to_dict()
    out = []
    for name in list(projects) + sorted(set(spent) - set(projects)):
        p = projects.get(name, {})
        num = lambda c: amount(p.get(c)) if text(p.get(c)) else None
        for c in ("Budget", "Adjustment"):
            if text(p.get(c)) and num(c) is None:
                raise InputError(f"Projects.xlsx: cannot read {c} for {name}: {p.get(c)}")
        end = day(p.get("End Date")) if text(p.get("End Date")) else None
        if text(p.get("End Date")) and end is None:
            raise InputError(f"Projects.xlsx: cannot read End Date for {name}: {p.get('End Date')}")
        left = max(0, (end.year - latest.year) * 12 + end.month - latest.month) if end else 0
        avg, actual = recent.get(name, 0) / AVERAGE_MONTHS, spent.get(name, 0)
        adj, budget = num("Adjustment") or 0, num("Budget")
        eac = actual + avg * left + adj
        out.append({"Project": name, "Budget": budget, "End Date": end, "Actual to Date": round(actual, 2),
                    "Monthly Average": round(avg, 2), "Months Left": left, "Adjustment": adj,
                    "Forecast at Completion": round(eac, 2),
                    "Under / (Over) Budget": None if budget is None else round(budget - eac, 2),
                    "Adjustment Reason": text(p.get("Adjustment Reason"))})
    return latest, out


# ---------- writing ----------
FONT = "Arial"
HEAD = PatternFill("solid", fgColor="1F3A5F")
INPUT = PatternFill("solid", fgColor="FFFF00")
MONEY, DATE = '#,##0;(#,##0);"-"', "yyyy-mm-dd"


def sheet(wb, title, heading, note):
    ws = wb.create_sheet(title)
    ws.sheet_view.showGridLines = False
    ws["A1"], ws["A2"] = heading, note
    ws["A1"].font = Font(name=FONT, size=14, bold=True)
    ws["A2"].font = Font(name=FONT, size=10, italic=True, color="595959")
    return ws


def header(ws, row, names, widths=None):
    for c, name in enumerate(names, 1):
        cell = ws.cell(row, c, name)
        cell.font, cell.fill = Font(name=FONT, size=10, bold=True, color="FFFFFF"), HEAD
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        if widths:
            ws.column_dimensions[get_column_letter(c)].width = widths[c - 1]


def put(ws, row, col, value, fmt=None, bold=False, color="000000"):
    cell = ws.cell(row, col, value)
    cell.font = Font(name=FONT, size=10, bold=bold, color=color)
    if fmt:
        cell.number_format = fmt
    return cell


def table(ws, top, names, widths, rows, formats):
    """Plain data table. Text from input files is never allowed to become a formula."""
    header(ws, top, names, widths)
    body = Font(name=FONT, size=10)
    for i, vals in enumerate(rows, top + 1):
        for c, v in enumerate(vals, 1):
            if v is None or v == "":
                continue
            cell = ws.cell(i, c, v)
            cell.font = body
            if isinstance(v, str):
                cell.data_type = "s"
            if names[c - 1] in formats:
                cell.number_format = formats[names[c - 1]]
    last = max(top + 1, top + len(rows))
    ws.freeze_panes = ws.cell(top + 1, 1)
    ws.auto_filter.ref = f"A{top}:{get_column_letter(len(names))}{last}"
    return last


def write_report(path, df, latest, fc):
    clean = df[df["status"] == "Clean"]
    flagged = df[df["id"] != ""].sort_values("decision", ascending=False, kind="stable")   # decided rows always fit
    removed = df[df["status"] == "Removed"]
    monthly = clean.groupby(["project", "category", clean["date"].dt.to_period("M").dt.to_timestamp()])["amount"].sum()
    cut = lambda part: f" Showing the first {LIST_LIMIT:,} of {len(part):,} rows." if len(part) > LIST_LIMIT else ""
    show = lambda r: (r.date.date() if not pd.isna(r.date) else text(r.raw_date),
                      r.amount if not pd.isna(r.amount) else text(r.raw_amount))
    wb = Workbook()
    wb.remove(wb.active)
    s = sheet(wb, "Summary", "PMO cost report", f"Costs up to {latest:%B %Y}. Every input row is accounted for below.")
    f = sheet(wb, "Forecast", "Forecast by project",
              "Forecast = actual to date + monthly average x months left + adjustment. "
              "Change budgets, end dates and adjustments in lookups/Projects.xlsx, then run again.")
    k = sheet(wb, "By category", "Actual cost by project and category", "Clean rows only.")
    v = sheet(wb, "Needs review", "Rows that need a person",
              "Choose Keep or Remove in the yellow column, save and close, then run the tool again. "
              "Undecided rows are not in the totals." + cut(flagged))
    c = sheet(wb, "Monthly costs", "Monthly costs", "Totals of the clean rows. Every clean row is in powerbi/clean_costs.csv.")
    x = sheet(wb, "Removed", "Removed rows", "Each row shows why it went and what it matched. "
              "The full list is in Removed rows.csv." + cut(removed))

    money = {"Amount": MONEY.replace("#,##0", "#,##0.00"), "Date": DATE}
    end = table(c, 4, ["Project", "Category", "Month", "Amount"], [24, 26, 12, 18],
                [[p, k_, m.date(), round(a, 2)] for (p, k_, m), a in monthly.items()], {**money, "Month": "mmm yyyy"})
    rng = lambda col: f"'Monthly costs'!${col}$5:${col}${end}"
    P, CAT, D, A = map(rng, "ABCD")

    vend = table(v, 4, ["Decision", "Status", "Why", "Compare With", "Project", "WBS", "Vendor No", "PO", "Document",
                        "Date", "Amount", "Description", "Source File", "Source Row", "Row ID"],
                 [12, 10, 42, 26, 22, 13, 11, 11, 13, 12, 15, 20, 20, 9, 15],
                 [[r.decision, {"Review": "Open", "Clean": "Kept", "Removed": "Removed"}[r.status], r.reasons, r.match,
                   r.project, r.wbs, r.vendor, r.po, r.doc, *show(r), r.text, r.file, r.row, r.id]
                  for r in flagged.head(LIST_LIMIT).itertuples()], money)
    for i in range(5, vend + 1):
        v.cell(i, 1).fill = INPUT
    dv = DataValidation(type="list", formula1='"Keep,Remove"', allow_blank=True)
    v.add_data_validation(dv)
    dv.add(f"A5:A{vend}")
    v.freeze_panes = "D5"

    table(x, 4, ["Why", "Matched", "Project", "WBS", "Vendor No", "PO", "Document", "Date", "Amount",
                 "Source File", "Source Row"], [42, 26, 22, 13, 11, 11, 13, 12, 15, 20, 9],
          [[r.reasons + (" (your decision)" if r.decision else ""), r.match, r.project, r.wbs, r.vendor, r.po, r.doc,
            *show(r), r.file, r.row] for r in removed.head(LIST_LIMIT).itertuples()], money)

    # Forecast: live formulas on Monthly costs
    put(f, 4, 1, "Latest month in data", bold=True)
    put(f, 4, 2, latest, "mmm yyyy", color="0000FF")
    put(f, 5, 1, "Months in the average", bold=True)
    put(f, 5, 2, AVERAGE_MONTHS, "0", color="0000FF").fill = INPUT
    put(f, 5, 3, "Change to test another average. Resets on the next run.", color="595959")
    names = ["Project", "Budget", "End Date", "Actual to Date", "Monthly Average", "Months Left", "Adjustment",
             "Forecast at Completion", "Under / (Over) Budget", "Status", "Adjustment Reason"]
    header(f, 7, names, [24, 15, 12, 15, 15, 9, 14, 16, 16, 14, 34])
    f.row_dimensions[7].height = 30
    for i, p in enumerate(fc, 8):
        put(f, i, 1, p["Project"]).data_type = "s"
        put(f, i, 2, p["Budget"], MONEY, color="0000FF")
        put(f, i, 3, p["End Date"], DATE, color="0000FF")
        put(f, i, 4, f"=SUMIFS({A},{P},$A{i})", MONEY, color="008000")
        put(f, i, 5, f'=SUMIFS({A},{P},$A{i},{D},">="&EDATE($B$4,1-$B$5))/$B$5', MONEY, color="008000")
        put(f, i, 6, f'=IF(C{i}="",0,MAX(0,(YEAR(C{i})-YEAR($B$4))*12+MONTH(C{i})-MONTH($B$4)))', "0")
        put(f, i, 7, p["Adjustment"], MONEY, color="0000FF")
        put(f, i, 8, f"=D{i}+E{i}*F{i}+G{i}", MONEY, bold=True)
        put(f, i, 9, f'=IF(B{i}="","",B{i}-H{i})', MONEY)
        put(f, i, 10, f'=IF(B{i}="","No budget",IF(I{i}<0,"Over budget","Within budget"))')
        if p["Adjustment Reason"]:
            put(f, i, 11, p["Adjustment Reason"]).data_type = "s"
    fl = 7 + len(fc)
    put(f, fl + 1, 1, "Total", bold=True)
    for col in "BDEGH":
        put(f, fl + 1, "ABCDEFGH".index(col) + 1, f"=SUM({col}8:{col}{fl})", MONEY, bold=True)
    f.conditional_formatting.add(f"J8:J{fl}", FormulaRule(formula=['$J8="Over budget"'],
                                 fill=PatternFill("solid", bgColor="F8CBAD"), font=Font(color="9C0006", bold=True)))
    f.freeze_panes = "B8"
    ch = BarChart()
    ch.type, ch.title, ch.height, ch.width = "col", "Budget and forecast by project", 8.5, 24
    for col, color in ((2, "A6A6A6"), (8, "1F3A5F")):
        ch.add_data(Reference(f, min_col=col, min_row=7, max_row=fl), titles_from_data=True)
        ch.series[-1].graphicalProperties.solidFill = color
    ch.set_categories(Reference(f, min_col=1, min_row=8, max_row=fl))
    ch.roundedCorners, ch.legend.position, ch.legend.overlay, ch.title.overlay = False, "b", False, False
    ch.x_axis.delete = ch.y_axis.delete = False
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="D9D9D9"))
    ch.y_axis.numFmt, ch.y_axis.title = '#,##0,,"M"', None
    f.add_chart(ch, f"A{fl + 4}")

    # Category grid
    cats = sorted(clean["category"].unique())
    header(k, 4, ["Project"] + cats + ["Total"], [24] + [16] * (len(cats) + 1))
    k.row_dimensions[4].height = 30
    for i, p in enumerate(fc, 5):
        put(k, i, 1, p["Project"]).data_type = "s"
        for j in range(len(cats)):
            put(k, i, j + 2, f"=SUMIFS({A},{P},$A{i},{CAT},{get_column_letter(j + 2)}$4)", MONEY, color="008000")
        put(k, i, len(cats) + 2, f"=SUM(B{i}:{get_column_letter(len(cats) + 1)}{i})", MONEY, bold=True)
    kl = 4 + len(fc)
    put(k, kl + 1, 1, "Total", bold=True)
    for j in range(2, len(cats) + 3):
        L = get_column_letter(j)
        put(k, kl + 1, j, f"=SUM({L}5:{L}{kl})", MONEY, bold=True)
    k.freeze_panes = "B5"

    # Summary
    header(s, 4, ["Where the rows went", "Rows", "Amount"], [44, 14, 20])
    review = df[df["status"] == "Review"]
    lines = [("Clean (used in the forecast)", len(clean), f"=SUM({A})"),
             ("Removed", len(removed), round(removed["amount"].sum(), 2)),
             ("Waiting for review (not in the forecast)", len(review), round(review["amount"].sum(), 2))]
    for i, (a, b, d) in enumerate(lines, 5):
        put(s, i, 1, a), put(s, i, 2, b, "#,##0", color="008000"), put(s, i, 3, d, MONEY, color="008000")
    put(s, 8, 1, "Total", bold=True), put(s, 8, 2, "=SUM(B5:B7)", "#,##0", True), put(s, 8, 3, "=SUM(C5:C7)", MONEY, True)
    put(s, 9, 1, "Rows read from the input files"), put(s, 9, 2, len(df), "#,##0", color="0000FF")
    put(s, 9, 3, round(df["amount"].sum(), 2), MONEY, color="0000FF")
    put(s, 10, 1, "Check"), put(s, 10, 2, '=IF(AND(B8=B9,ABS(C8-C9)<1),"All rows accounted for","DOES NOT MATCH")', bold=True)
    header(s, 12, ["Projects", "", ""])
    for i, (a, b, fmt) in enumerate([
            ("Total budget", f"=Forecast!B{fl + 1}", MONEY), ("Actual to date", f"=Forecast!D{fl + 1}", MONEY),
            ("Forecast at completion", f"=Forecast!H{fl + 1}", MONEY),
            ("Projects over budget", f'=COUNTIF(Forecast!J8:J{fl},"Over budget")', "0")], 13):
        put(s, i, 1, a), put(s, i, 2, b, fmt, color="008000")
    s.column_dimensions["B"].width = 24
    header(s, 18, ["Why rows were removed or flagged", "Rows", ""])
    out_ = df[df["status"] != "Clean"]
    why = Counter()
    for (status, reasons), n in out_.groupby(["status", "reasons"]).size().items():
        for reason in reasons.split("; "):
            why[("Removed: " if status == "Removed" else "Review: ") + reason] += n
    for i, (a, n) in enumerate(sorted(why.items()), 19):
        put(s, i, 1, a), put(s, i, 2, n, "#,##0")
    s.column_dimensions["A"].width = 58

    for ws in wb:
        ws.page_setup.orientation, ws.page_setup.fitToHeight = "landscape", 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    tmp = path.with_name("~writing.xlsx")
    wb.save(tmp)
    os.replace(tmp, path)


def write_csvs(out, df, fc):
    folder = out / "powerbi"
    folder.mkdir(parents=True, exist_ok=True)
    cols = {"project": "Project", "category": "Category", "wbs": "WBS", "wbs_name": "WBS Name", "company": "Company Code",
            "company_name": "Company Name", "site": "Site", "vendor": "Vendor No", "vendor_name": "Vendor Name",
            "po": "PO", "ppa": "PPA", "doc": "Document", "line": "Line", "date": "Date", "amount": "Amount",
            "file": "Source File"}
    save = lambda part, names, path: part[list(names)].rename(columns=names).to_csv(
        path, index=False, encoding="utf-8-sig", date_format="%Y-%m-%d")
    save(df[df["status"] == "Clean"], cols, folder / "clean_costs.csv")
    save(df[df["status"] == "Removed"], {"reasons": "Why", "match": "Matched", **cols, "row": "Source Row"},
         out / "Removed rows.csv")
    pd.DataFrame(fc).to_csv(folder / "forecast.csv", index=False, encoding="utf-8-sig")


def write_dashboards(out, df, fc, demo):
    """The PDF dashboard, and one small workbook with the same data for Power BI."""
    clean = df[df["status"] == "Clean"]
    costs = clean.assign(Month=clean["date"].dt.to_period("M").dt.to_timestamp(),
                         vendor_name=clean["vendor_name"].replace("", "(No vendor)"))
    costs = costs.groupby(["Month", "project", "category", "vendor_name"], as_index=False)["amount"].sum().round(2)
    costs.columns = ["Month", "Project", "Category", "Vendor Name", "Amount"]
    table_fc = pd.DataFrame(fc)
    with pd.ExcelWriter(out / "powerbi" / "PMO dashboard data.xlsx", engine="openpyxl", date_format="yyyy-mm-dd",
                        datetime_format="yyyy-mm-dd") as xw:
        for name, part in (("Costs", costs), ("Forecast", table_fc)):
            part.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            t = Table(displayName=name, ref=ws.dimensions)
            t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
            ws.add_table(t)
    review = df.loc[df["status"] == "Review", "amount"].sum()
    for c in ("Budget", "Under / (Over) Budget"):
        table_fc[c] = pd.to_numeric(table_fc[c])
    return make_dashboard.make(out, costs, table_fc, review, " All data is made up." if demo else "")


def run(inp, out, today=None):
    inp, out = Path(inp), Path(out)
    out.mkdir(parents=True, exist_ok=True)
    if (out / f"~${OUT_NAME}").exists():
        raise InputError(f"Close {OUT_NAME} in Excel first, then run again.")
    decisions = read_decisions(out / OUT_NAME)
    look = load_lookups(inp / "lookups")
    df = classify(load_costs(inp / "costs"), look, decisions, today)
    clean = df[df["status"] == "Clean"]
    if clean.empty:
        raise InputError("No usable cost rows were found.")
    latest, fc = forecast(clean, look["projects"])
    write_report(out / OUT_NAME, df, latest, fc)
    write_csvs(out, df, fc)
    write_dashboards(out, df, fc, demo=(inp / "planted.json").exists())
    return df, fc


def main():
    here = Path(__file__).resolve().parent
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else here / "output"
    start = time.time()
    try:
        df, fc = run(sys.argv[1] if len(sys.argv) > 1 else here / "input", out)
    except InputError as e:
        sys.exit(f"\nSTOPPED: {e}")
    n = Counter(df["status"])
    print(f"\nRead {len(df):,} rows in {time.time() - start:.0f} seconds\n  Clean:        {n['Clean']:,}\n"
          f"  Removed:      {n['Removed']:,}\n  Needs review: {n['Review']:,}\n\nReport: {out / OUT_NAME}")


if __name__ == "__main__":
    main()
