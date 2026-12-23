"""Run with: python -m pytest test_pmo_tool.py"""
import shutil
from collections import Counter
from datetime import date, datetime

import pandas as pd
import pytest
from openpyxl import load_workbook

import make_dashboard
import make_demo_data
import pmo_tool as t

TODAY = date(2026, 12, 22)
LOOK = {"wbs": {"W1": {"WBS Name": "n", "Category": "c", "Project": "P"}}, "company": {}, "vendor": {}, "projects": {}}


@pytest.fixture(scope="module")
def demo(tmp_path_factory):
    d = tmp_path_factory.mktemp("demo")
    planted = make_demo_data.main(d / "in", n_rows=4000)
    rows, fc = t.run(d / "in", d / "out", TODAY)
    return d, planted, rows, fc


def test_finds_exactly_what_was_planted(demo):
    _, planted, rows, _ = demo
    count = lambda s: dict(Counter(rows.loc[rows["status"] == s, "reasons"]))
    assert len(rows) == planted["raw_rows"]
    assert count("Removed") == planted["removed"]
    assert count("Review") == planted["review"]


def test_decisions_survive_reruns(demo, tmp_path):
    d, _, rows, _ = demo
    path = tmp_path / t.OUT_NAME
    shutil.copy(d / "out" / t.OUT_NAME, path)
    wb = load_workbook(path)
    ws = wb["Needs review"]
    ids = {}
    for i in range(5, ws.max_row + 1):
        if "Same PO in two" in ws.cell(i, 3).value and len(ids) < 2:
            choice = "Remove" if ids else "keep"
            ws.cell(i, 1).value = choice
            ids[ws.cell(i, 15).value] = choice.capitalize()
    wb.save(path)
    for _ in range(2):
        again, _ = t.run(d / "in", tmp_path, TODAY)
        got = {i: s for i, s in zip(again["id"], again["status"]) if i in ids}
        assert got == {i: {"Keep": "Clean", "Remove": "Removed"}[c] for i, c in ids.items()}


def row(**kw):
    return {"file": "f", "row": 2, "company": "", "doc": "", "line": "", "date": date(2026, 5, 1), "wbs": "W1",
            "vendor": "", "po": "", "ppa": "", "amount": 10.0, "text": "", "raw_date": "", "raw_amount": "10", **kw}


def status(*rows):
    df = pd.DataFrame(rows)
    df["date"] = pd.to_datetime(df["date"])
    return t.classify(df, LOOK, {}, TODAY)["status"].tolist()


def test_real_costs_are_not_treated_as_duplicates():
    assert status(row(doc="1", line="1", po="5"), row(doc="2", line="1", po="5")) == ["Clean"] * 2      # two invoices
    assert status(row(doc="1", line="1"), row(doc="1", line="2")) == ["Clean"] * 2                      # two lines
    assert status(row(doc="1"), row(doc="1", date=date(2025, 5, 1))) == ["Clean"] * 2                   # SAP reuses numbers
    assert status(row(doc="1", ppa="A"), row(doc="2", ppa="A")) == ["Clean"] * 2                        # same PPA
    assert status(row(po="5"), row(po="5", date=date(2026, 6, 1))) == ["Clean"] * 2                     # next month


def test_nothing_is_lost_and_totals_agree(demo):
    d, _, df, fc = demo
    clean = pd.read_csv(d / "out" / "powerbi" / "clean_costs.csv", low_memory=False)
    ws = load_workbook(d / "out" / t.OUT_NAME)["Monthly costs"]
    total = df.loc[df["status"] == "Clean", "amount"].sum()
    assert len(clean) == (df["status"] == "Clean").sum()
    assert clean["Amount"].sum() == pytest.approx(total)
    assert sum(r[3] for r in ws.iter_rows(min_row=5, values_only=True)) == pytest.approx(total, abs=1)
    assert sum(p["Actual to Date"] for p in fc) == pytest.approx(total, abs=1)


def test_duplicate_rules():
    assert status(row(doc="1", po="5"), row(po="5")) == ["Clean", "Removed"]
    assert status(row(po="5"), row(doc="1", po="5")) == ["Removed", "Clean"]       # file order does not matter
    assert status(row(po="5"), row(po="5", file="g")) == ["Clean", "Review"]
    assert status(row(doc="1", date=date(2027, 1, 1))) == ["Review"]


@pytest.mark.parametrize("raw,want", [("1,234.50", 1234.5), ("500-", -500), ("(500)", -500), ("$ 12", 12), (7, 7),
                                      ("1.234,50", None), ("TBC", None), (None, None), (float("nan"), None)])
def test_amounts(raw, want):
    assert t.amount(raw) == want


def test_codes_and_dates():
    assert {t.po_code(x) for x in ("PO-10045", "po 10045", "10045 ", 10045.0, "0010045")} == {"10045"}
    assert t.code("0000700001") == t.code(700001) == "700001"
    assert t.day("31.05.2026") == t.day("2026-05-31") == t.day(datetime(2026, 5, 31)) == date(2026, 5, 31)
    assert t.day("03/04/2026") is None and t.day(pd.NaT) is None


def dash_input(months, projects):
    """projects: name -> (budget, monthly spend, months left)"""
    costs = pd.DataFrame([{"Month": pd.Timestamp(2026, m, 1), "Category": "Construction", "Vendor Name": "V", "Amount": s}
                          for m in range(1, months + 1) for _, s, _ in projects.values()])
    fc = pd.DataFrame([{"Project": p, "Budget": b, "End Date": None, "Actual to Date": s * months, "Monthly Average": s,
                        "Months Left": left, "Adjustment": 0, "Forecast at Completion": s * (months + left),
                        "Under / (Over) Budget": None if b is None else b - s * (months + left)}
                       for p, (b, s, left) in projects.items()])
    return costs, fc.astype({"Budget": float, "Under / (Over) Budget": float})


def test_dashboard_numbers():
    costs, fc = dash_input(6, {"Over": (1000, 100, 6), "Fine": (5000, 100, 6)})
    a = make_dashboard.analyse(costs, fc, 0)
    assert a["over"]["Project"].tolist() == ["Over"]
    assert a["over"]["over"].iloc[0] == 200                          # 1,200 forecast against 1,000
    assert a["over"]["needed"].iloc[0] == pytest.approx(400 / 6)     # 400 left over 6 months
    assert a["change"] == 0
    t = make_dashboard.power_bi_table(a)                             # plain sums must give the dashboard numbers
    assert (t["Budget"].sum(), t["Forecast"].sum(), t["Projects Over"].sum()) == (6000, 2400, 1)
    assert t["Earlier Months"].sum() == t["Actual to Date"].sum() == 1200
    h = t.dropna(subset=["Headline For"]).set_index("Headline For")["Headline"]
    assert h["Page 1"] == "The portfolio is within budget overall, but 1 project will overspend"
    assert h["Overruns"] == "Over has the largest overrun"
    assert h["Outlook"] == "1 project is forecast to finish over budget"


def test_power_bi_query_keeps_awkward_names_in_place():
    costs, fc = dash_input(6, {'A "B" | C ~ #(D)': (1000, 100, 6)})
    t = make_dashboard.power_bi_table(make_dashboard.analyse(costs, fc, 0))
    q = make_dashboard.power_bi_query(t)
    data = q.split('Text.Split("', 1)[1].split('", "~")', 1)[0]
    assert '"' not in data.replace('""', "") and "\n" not in q
    rows = [r.split("|") for r in data.split("~")]
    assert {len(r) for r in rows} == {len(t.columns)} and len(rows) == len(t) + 1
    assert rows[1][0] == 'A ""B"" / C - #(#)(D)'


@pytest.mark.parametrize("months,projects", [
    (1, {"One month": (1000, 100, 6)}),
    (6, {"No budget": (None, 100, 6)}),
    (6, {"All fine": (9000, 100, 6)}),
    (6, {"Finished but over": (100, 100, 0), "Budget used up": (300, 100, 4)}),
    (12, {f"A project with a very long name number {i}": (1000, 100 + i, 6) for i in range(25)}),
])
def test_dashboard_draws_unusual_data(tmp_path, months, projects):
    make_dashboard.make(tmp_path, *dash_input(months, projects), 0)
    assert (tmp_path / "Executive dashboard.pdf").stat().st_size > 5000


def test_clear_errors(tmp_path):
    (tmp_path / "c").mkdir()
    pd.DataFrame({"WBS": ["W1"], "Cost": [1]}).to_excel(tmp_path / "c" / "bad.xlsx", index=False)
    with pytest.raises(t.InputError, match="no column for date"):
        t.load_costs(tmp_path / "c")
    pd.DataFrame({"WBS": ["W1", "W1"], "Project": ["A", "B"]}).to_excel(tmp_path / "w.xlsx", index=False)
    with pytest.raises(t.InputError, match="listed twice"):
        t.load_lookup([tmp_path / "w.xlsx"], "WBS")
