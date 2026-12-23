"""PMO cost tool: combine cost files, remove duplicates, add lookups, forecast.

Reads   input/costs/*.xlsx|csv and input/lookups/*.xlsx
Writes  output/PMO report.xlsx and output/powerbi/*.csv
Usage:  python pmo_tool.py [input folder] [output folder]
"""
import hashlib
import math
import os
import re
import sys
import time
from collections import Counter, defaultdict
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

AVERAGE_MONTHS = 3          # the forecast uses the average of this many latest months
OUT_NAME = "PMO report.xlsx"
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
        return pd.read_csv(path, dtype=str, encoding="utf-8-sig")
    return pd.read_excel(path, dtype=object)


def load_costs(folder):
    paths = files_in(folder)
    if not paths:
        raise InputError(f"No cost files found in {folder}")
    rows, currencies = [], set()
    for path in paths:
        df = read(path)
        found = {}
        for col in df.columns:
            for field, names in COLUMNS.items():
                if text(col).lower() in names:
                    if field in found:
                        raise InputError(f"{path.name}: '{found[field]}' and '{col}' both look like {field}")
                    found[field] = col
        missing = [f for f in REQUIRED if f not in found]
        if missing:
            raise InputError(f"{path.name}: no column for {', '.join(missing)}. Columns are: "
                             + ", ".join(map(str, df.columns)))
        cols = {f: df[c].tolist() for f, c in found.items()}
        for i in range(len(df)):
            raw = {f: vals[i] for f, vals in cols.items()}
            if not any(text(v) for v in raw.values()):
                continue
            g = raw.get
            if text(g("currency")):
                currencies.add(text(g("currency")).upper())
            rows.append({
                "file": path.name, "row": i + 2, "company": code(g("company")), "doc": code(g("doc")),
                "line": code(g("line")), "date": day(g("date")), "wbs": text(g("wbs")).upper(),
                "vendor": code(g("vendor")), "po": po_code(g("po")), "ppa": text(g("ppa")),
                "amount": amount(g("amount")), "text": text(g("text")),
                "raw_date": text(g("date")), "raw_amount": text(g("amount"))})
    if len(currencies) > 1:
        raise InputError("The files mix currencies (" + ", ".join(sorted(currencies))
                         + "). Convert them to one currency first.")
    return rows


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
def classify(rows, look, decisions, today=None):
    """Sets status on every row: Clean, Removed or Review. Nothing is dropped."""
    today = today or date.today()
    where = lambda r: f"{r['file']} row {r['row']}"
    seen_ids = Counter()
    for r in rows:
        content = "|".join(str(r[k]) for k in ("file", "company", "doc", "line", "raw_date", "wbs", "vendor",
                                               "po", "raw_amount", "text"))
        seen_ids[content] += 1
        r["id"] = "R" + hashlib.sha1(f"{content}|{seen_ids[content]}".encode()).hexdigest()[:12]
        r.update(status="Clean", reasons=[], match="", decision="")
        w = look["wbs"].get(r["wbs"], {})
        r["project"] = w.get("Project") or UNMAPPED
        r["wbs_name"], r["category"] = w.get("WBS Name", ""), w.get("Category") or UNMAPPED
        r["company_name"] = look["company"].get(r["company"], {}).get("Company Name", "")
        r["site"] = look["company"].get(r["company"], {}).get("Site", "")
        r["vendor_name"] = look["vendor"].get(r["vendor"], {}).get("Vendor Name", "")
        if r["amount"] is None:
            r["reasons"].append("Unreadable amount")
        if r["date"] is None:
            r["reasons"].append("Unreadable date")
        elif r["date"] > today:
            r["reasons"].append("Date is in the future")
        if r["wbs"] not in look["wbs"] or (r["company"] and r["company"] not in look["company"]) \
                or (r["vendor"] and r["vendor"] not in look["vendor"]):
            r["reasons"].append("Code not in lookup")
        if not r["doc"] and not r["po"]:
            r["reasons"].append("No document or PO number")

    def remove(r, reason, other):
        r.update(status="Removed", reasons=[reason], match=where(other))

    # 1. SAP rows: company + document + line + year identifies one cost.
    first, exact, by_month = {}, {}, defaultdict(list)
    for r in rows:
        if not r["doc"]:
            continue
        key = (r["company"], r["doc"], r["line"], r["date"].year if r["date"] else None)
        details = lambda x: (x["wbs"], x["vendor"], x["po"], x["date"], x["amount"], x["raw_amount"]
                             if x["amount"] is None else "")
        other = first.setdefault(key, r)
        if other is not r:
            if details(other) == details(r):
                remove(r, "Same SAP document line", other)
                continue
            r["reasons"].append("Same SAP document line, details differ")
            r["match"] = where(other)
        if r["po"] and r["date"] and not r["reasons"]:
            exact.setdefault((r["po"], r["wbs"], r["vendor"], r["date"], r["amount"]), r)
            by_month[(r["po"], r["wbs"], r["date"].year, r["date"].month)].append(r)

    # 2. Department rows have no SAP number, so compare on PO + WBS + vendor + date + amount.
    dept = {}
    for r in rows:
        if r["doc"] or not r["po"] or not r["date"] or r["amount"] is None:
            continue
        key = (r["po"], r["wbs"], r["vendor"], r["date"], r["amount"])
        month = (r["po"], r["wbs"], r["date"].year, r["date"].month)
        if key in exact:
            remove(r, "Already in SAP", exact[key])
        elif (r["file"], key) in dept:
            remove(r, "Repeated in the same file", dept[(r["file"], key)])
        else:
            near = by_month.get(month, [])
            if near:
                across = near[0]["file"] != r["file"] and not near[0]["doc"]
                r["reasons"].append("Same PO in two department files" if across
                                    else "Same PO, WBS and month, details differ")
                r["match"] = where(near[0])
            dept[(r["file"], key)] = r
            by_month[month].append(r)

    # 3. Apply decisions typed into the previous report.
    for r in rows:
        if r["status"] == "Clean" and r["reasons"]:
            r["status"] = "Review"
            r["decision"] = decisions.get(r["id"], "")
            if r["decision"] == "Remove":
                r["status"] = "Removed"
            elif r["decision"] == "Keep" and r["amount"] is not None and r["date"]:
                r["status"] = "Clean"
    return rows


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
    latest = max(r["date"] for r in clean).replace(day=1)
    start = add_months(latest, 1 - AVERAGE_MONTHS)
    spent, recent = defaultdict(float), defaultdict(float)
    for r in clean:
        spent[r["project"]] += r["amount"]
        if r["date"] >= start:
            recent[r["project"]] += r["amount"]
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
        avg = recent[name] / AVERAGE_MONTHS
        adj, budget = num("Adjustment") or 0, num("Budget")
        eac = spent[name] + avg * left + adj
        out.append({"Project": name, "Budget": budget, "End Date": end, "Actual to Date": round(spent[name], 2),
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


def write_report(path, rows, latest, fc):
    clean = [r for r in rows if r["status"] == "Clean"]
    flagged = [r for r in rows if r["reasons"] and (r["status"] == "Review" or r["decision"])]
    removed = [r for r in rows if r["status"] == "Removed"]
    wb = Workbook()
    wb.remove(wb.active)
    s = sheet(wb, "Summary", "PMO cost report", f"Costs up to {latest:%B %Y}. Every input row is accounted for below.")
    f = sheet(wb, "Forecast", "Forecast by project",
              "Forecast = actual to date + monthly average x months left + adjustment. "
              "Change budgets, end dates and adjustments in lookups/Projects.xlsx, then run again.")
    k = sheet(wb, "By category", "Actual cost by project and category", "Clean rows only.")
    v = sheet(wb, "Needs review", "Rows that need a person",
              "Choose Keep or Remove in the yellow column, save and close, then run the tool again. "
              "Undecided rows are not in the totals.")
    c = sheet(wb, "Clean data", "Clean data", "One row per real cost, with lookup details added.")
    x = sheet(wb, "Removed", "Removed rows", "Nothing is deleted silently: each row shows why it went and what it matched.")

    money = {"Amount": MONEY.replace("#,##0", "#,##0.00"), "Date": DATE}
    end = table(c, 4, ["Project", "Category", "WBS", "WBS Name", "Company Code", "Company Name", "Site", "Vendor No",
                       "Vendor Name", "PO", "PPA", "Document", "Line", "Date", "Amount", "Source File", "Source Row"],
                [22, 25, 13, 28, 11, 24, 10, 11, 18, 11, 12, 13, 7, 12, 15, 20, 9],
                [[r["project"], r["category"], r["wbs"], r["wbs_name"], r["company"], r["company_name"], r["site"],
                  r["vendor"], r["vendor_name"], r["po"], r["ppa"], r["doc"], r["line"], r["date"], r["amount"],
                  r["file"], r["row"]] for r in clean], money)
    rng = lambda col: f"'Clean data'!${col}$5:${col}${end}"
    P, CAT, D, A = rng("A"), rng("B"), rng("N"), rng("O")

    vend = table(v, 4, ["Decision", "Status", "Why", "Compare With", "Project", "WBS", "Vendor No", "PO", "Document",
                        "Date", "Amount", "Description", "Source File", "Source Row", "Row ID"],
                 [12, 10, 42, 26, 22, 13, 11, 11, 13, 12, 15, 20, 20, 9, 15],
                 [[r["decision"], {"Review": "Open", "Clean": "Kept", "Removed": "Removed"}[r["status"]],
                   "; ".join(r["reasons"]), r["match"], r["project"], r["wbs"], r["vendor"], r["po"], r["doc"],
                   r["date"] or r["raw_date"], r["amount"] if r["amount"] is not None else r["raw_amount"],
                   r["text"], r["file"], r["row"], r["id"]] for r in flagged], money)
    for i in range(5, vend + 1):
        v.cell(i, 1).fill = INPUT
    dv = DataValidation(type="list", formula1='"Keep,Remove"', allow_blank=True)
    v.add_data_validation(dv)
    dv.add(f"A5:A{vend}")
    v.freeze_panes = "D5"

    xend = table(x, 4, ["Why", "Matched", "Project", "WBS", "Vendor No", "PO", "Document", "Date", "Amount",
                        "Source File", "Source Row"], [42, 26, 22, 13, 11, 11, 13, 12, 15, 20, 9],
                 [["; ".join(r["reasons"]) + (" (your decision)" if r["decision"] else ""), r["match"], r["project"],
                   r["wbs"], r["vendor"], r["po"], r["doc"], r["date"] or r["raw_date"],
                   r["amount"] if r["amount"] is not None else r["raw_amount"], r["file"], r["row"]]
                  for r in removed], money)

    # Forecast: live formulas on Clean data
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
    cats = sorted({r["category"] for r in clean})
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
    raw_total = round(sum(r["amount"] or 0 for r in rows), 2)
    lines = [("Clean (used in the forecast)", f"=COUNT({D})", f"=SUM({A})"),
             ("Removed", f"=COUNTA(Removed!$A$5:$A${xend})", f"=SUM(Removed!$I$5:$I${xend})"),
             ("Waiting for review (not in the forecast)", f"=COUNTIF('Needs review'!$B$5:$B${vend},\"Open\")",
              f"=SUMIFS('Needs review'!$K$5:$K${vend},'Needs review'!$B$5:$B${vend},\"Open\")")]
    for i, (a, b, d) in enumerate(lines, 5):
        put(s, i, 1, a), put(s, i, 2, b, "#,##0", color="008000"), put(s, i, 3, d, MONEY, color="008000")
    put(s, 8, 1, "Total", bold=True), put(s, 8, 2, "=SUM(B5:B7)", "#,##0", True), put(s, 8, 3, "=SUM(C5:C7)", MONEY, True)
    put(s, 9, 1, "Rows read from the input files"), put(s, 9, 2, len(rows), "#,##0", color="0000FF")
    put(s, 9, 3, raw_total, MONEY, color="0000FF")
    put(s, 10, 1, "Check"), put(s, 10, 2, '=IF(AND(B8=B9,ABS(C8-C9)<0.01),"All rows accounted for","DOES NOT MATCH")', bold=True)
    header(s, 12, ["Projects", "", ""])
    for i, (a, b, fmt) in enumerate([
            ("Total budget", f"=Forecast!B{fl + 1}", MONEY), ("Actual to date", f"=Forecast!D{fl + 1}", MONEY),
            ("Forecast at completion", f"=Forecast!H{fl + 1}", MONEY),
            ("Projects over budget", f'=COUNTIF(Forecast!J8:J{fl},"Over budget")', "0")], 13):
        put(s, i, 1, a), put(s, i, 2, b, fmt, color="008000")
    s.column_dimensions["B"].width = 24
    header(s, 18, ["Why rows were removed or flagged", "Rows", ""])
    why = Counter(("Removed: " if r["status"] == "Removed" else "Review: ") + reason
                  for r in rows if r["status"] != "Clean" for reason in r["reasons"])
    for i, (a, n) in enumerate(sorted(why.items()), 19):
        put(s, i, 1, a), put(s, i, 2, n, "#,##0")
    s.column_dimensions["A"].width = 58

    for ws in wb:
        ws.page_setup.orientation, ws.page_setup.fitToHeight = "landscape", 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    tmp = path.with_name("~writing.xlsx")
    wb.save(tmp)
    os.replace(tmp, path)


def write_powerbi(folder, rows, fc):
    folder.mkdir(parents=True, exist_ok=True)
    cols = {"project": "Project", "category": "Category", "wbs": "WBS", "wbs_name": "WBS Name", "company": "Company Code",
            "company_name": "Company Name", "site": "Site", "vendor": "Vendor No", "vendor_name": "Vendor Name",
            "po": "PO", "ppa": "PPA", "doc": "Document", "line": "Line", "date": "Date", "amount": "Amount",
            "file": "Source File"}
    pd.DataFrame([r for r in rows if r["status"] == "Clean"])[list(cols)].rename(columns=cols).to_csv(
        folder / "clean_costs.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(fc).to_csv(folder / "forecast.csv", index=False, encoding="utf-8-sig")


def run(inp, out, today=None):
    inp, out = Path(inp), Path(out)
    out.mkdir(parents=True, exist_ok=True)
    if (out / f"~${OUT_NAME}").exists():
        raise InputError(f"Close {OUT_NAME} in Excel first, then run again.")
    decisions = read_decisions(out / OUT_NAME)
    look = load_lookups(inp / "lookups")
    rows = classify(load_costs(inp / "costs"), look, decisions, today)
    clean = [r for r in rows if r["status"] == "Clean"]
    if not clean:
        raise InputError("No usable cost rows were found.")
    latest, fc = forecast(clean, look["projects"])
    write_report(out / OUT_NAME, rows, latest, fc)
    write_powerbi(out / "powerbi", rows, fc)
    return rows, fc


def main():
    here = Path(__file__).resolve().parent
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else here / "output"
    start = time.time()
    try:
        rows, fc = run(sys.argv[1] if len(sys.argv) > 1 else here / "input", out)
    except InputError as e:
        sys.exit(f"\nSTOPPED: {e}")
    n = Counter(r["status"] for r in rows)
    print(f"\nRead {len(rows):,} rows in {time.time() - start:.0f} seconds\n  Clean:        {n['Clean']:,}\n"
          f"  Removed:      {n['Removed']:,}\n  Needs review: {n['Review']:,}\n\nReport: {out / OUT_NAME}")


if __name__ == "__main__":
    main()
