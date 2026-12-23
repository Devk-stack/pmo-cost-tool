"""Two-page executive dashboard (PDF and PNG) from the tool's output.

Style: headline states the finding, blue bars, one amber accent, direct labels.
Every headline is worked out from the data, so it stays true when the data changes.
pmo_tool.py runs this after every update.
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.patches import FancyBboxPatch

CURRENCY = "$"
RECENT = 3          # compare the latest 3 months with the months before
# Amber = over budget or needs attention, blue = normal. AMBER_TEXT is darker so words stay readable on white.
BLUE, AMBER, AMBER_TEXT = "#2A6FB0", "#D98200", "#9A5B00"
INK, MUTED, LINE, PAGE = "#1F2328", "#6B7280", "#E3E5E8", "#F7F7F8"
plt.rcParams.update({"font.family": ["Arial", "DejaVu Sans"], "pdf.fonttype": 42, "text.parse_math": False})


def money(v, plus=False):
    sign = "-" if v < 0 else "+" if plus and v > 0 else ""
    v = abs(v)
    for size, unit in ((1e9, "B"), (1e6, "M"), (1e3, "K")):
        if v >= size * 0.9995:
            return f"{sign}{CURRENCY}{v / size:,.1f}{unit}"
    return f"{sign}{CURRENCY}{v:,.0f}"


def names(items):
    items = list(items)
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " and " + items[-1]


def count(n, word):
    return f"{n} {word}{'' if n == 1 else 's'}"


def short(s, n=26):
    return s if len(s) <= n else s[:n - 1] + "…"


# ---------- findings ----------
def analyse(costs, fc, review):
    """All numbers shown on the dashboard. No drawing here."""
    fc = fc.copy()
    fc["over"] = -fc["Under / (Over) Budget"]
    known = fc[fc["Budget"].notna()]
    a = {"fc": fc, "known": known, "review": review}
    a["budget"], a["actual"] = known["Budget"].sum(), fc["Actual to Date"].sum()
    a["forecast"], a["gap"] = known["Forecast at Completion"].sum(), known["over"].sum()
    a["over"] = known[known["over"] > 0].sort_values("over", ascending=False)
    a["no_budget"] = fc[fc["Budget"].isna()]["Project"].tolist()

    monthly = costs.groupby("Month")["Amount"].sum()
    monthly = monthly.reindex(pd.date_range(monthly.index.min(), monthly.index.max(), freq="MS"), fill_value=0)
    a["monthly"], a["change"] = monthly, None
    if len(monthly) >= RECENT * 2:
        start, before_n = monthly.index[-RECENT], len(monthly) - RECENT
        now, before = costs[costs["Month"] >= start], costs[costs["Month"] < start]
        a["change"] = monthly[-RECENT:].mean() - monthly[:-RECENT].mean()
        a["change_pct"] = a["change"] / monthly[:-RECENT].mean() if monthly[:-RECENT].mean() > 0 else None
        for col in ("Category", "Vendor Name"):
            a[col] = (now.groupby(col)["Amount"].sum() / RECENT).sub(
                before.groupby(col)["Amount"].sum() / before_n, fill_value=0).sort_values(ascending=False)
    a["vendors"] = costs.groupby("Vendor Name")["Amount"].sum().sort_values(ascending=False)

    # Monthly spend each over-budget project would have to hold to finish on budget
    o = a["over"].copy()
    left = o["Budget"] - o["Actual to Date"] - o["Adjustment"].fillna(0)
    o["needed"] = (left / o["Months Left"].where(o["Months Left"] > 0)).clip(lower=0)
    a["over"] = o
    return a


def decisions(a):
    """[(what to decide, why)], most important first."""
    o = a["over"]
    acts = []
    for r in o.head(3).to_dict("records"):
        if r["Months Left"] > 0 and r["needed"] > 0:
            acts.append((f"{r['Project']}: hold spend to {money(r['needed'])} a month, or approve {money(r['over'])} more",
                         f"Now running at {money(r['Monthly Average'])} a month with {count(int(r['Months Left']), 'month')} left"))
        else:
            acts.append((f"{r['Project']}: approve {money(r['over'])} more, or cut scope",
                         "The budget is already used up" if r["Months Left"] > 0 else "The end date has been reached"))
    if a["change"] is not None and a.get("change_pct") is not None and a["change_pct"] >= 0.03:
        cat, ven = a["Category"], a["Vendor Name"]
        acts.append((f"Review {cat.index[0]} spending, starting with {ven.index[0]}",
                     f"{cat.index[0]} is up {money(cat.iloc[0])} a month; {ven.index[0]} is up {money(ven.iloc[0])} a month"))
    if a["no_budget"]:
        acts.append((f"Set budgets for {names([short(p) for p in a['no_budget'][:2]])}", "These projects cannot be tracked without one"))
    if not acts:
        acts = [("No decisions needed this month", "Every project is forecast within budget")]
    return acts[:4]


def headlines(a, note=""):
    """Every headline, worked out from the data. The PDF and Power BI both use these."""
    n_over, n, o, v = len(a["over"]), len(a["known"]), a["over"], a["vendors"]
    pct = a["gap"] / a["budget"] if a["budget"] else 0
    up = a["change"] is not None and a.get("change_pct") is not None
    rising = up and a["change_pct"] >= 0.03
    h = {}
    if not n:
        h["Page 1"] = f"{money(a['actual'])} spent to date; no project budgets are set yet"
    elif a["gap"] > 0:
        h["Page 1"] = f"The portfolio is heading {money(a['gap'])} ({pct:.0%}) over budget, driven by {count(n_over, 'project')}"
    elif n_over:
        h["Page 1"] = f"The portfolio is within budget overall, but {count(n_over, 'project')} will overspend"
    else:
        h["Page 1"] = ("The project is" if n == 1 else f"All {n} projects are") + " forecast to finish within budget"

    h["Overruns"] = (f"{names(short(p, 22) for p in o['Project'].head(2))} {'has' if n_over == 1 else 'have'} the largest "
                     f"overrun{'s' if n_over > 1 else ''}" if n_over else
                     "No project is forecast over budget" if n else "No budgets to compare with yet")
    h["Monthly limit"] = ("To finish on budget, monthly spend has to fall now" if (o["Months Left"] > 0).any() else
                          "No spending cuts are needed to finish on budget" if n else "Spending limits need a budget first")
    h["Monthly trend"] = ("Monthly spend" if not up else
                          f"Monthly spend is up {a['change_pct']:.0%} in the last {RECENT} months" if rising else
                          f"Monthly spend is down {-a['change_pct']:.0%} in the last {RECENT} months" if a["change_pct"] <= -0.03
                          else "Monthly spend is steady")
    h["What changed"] = "Cost by category" if not up else "No single category is pushing costs up"
    if rising:
        c = a["Category"]
        h["What changed"] = f"{c.index[0]} " + ("explains almost all of the rise" if c.iloc[0] / a["change"] >= 0.85
                                                else "is the largest part of the rise")

    cut = (o["Monthly Average"] - o["needed"]).sum()
    h["Page 2"] = ("Set project budgets to see where action is needed" if not n else
                   "No project needs more budget this month" if not n_over else
                   f"Decision needed: cut {money(cut)} a month from {count(n_over, 'project')}, or approve {money(o['over'].sum())} more"
                   if (o["needed"] > 0).all() else
                   f"Decision needed: {count(n_over, 'project')} will need {money(o['over'].sum())} more, or less scope")
    h["Vendors"] = (f"{short(v.index[0], 22)} takes {v.iloc[0] / v.sum():.0%} of all spend" if big_vendor(v)
                    else "No vendor dominates spend")
    h["Outlook"] = (f"{count(n_over, 'project')} {'is' if n_over == 1 else 'are'} forecast to finish over budget" if n_over else
                    "No project is forecast over budget" if n else "No project budgets are set yet")
    h["Footer"] = f"PMO executive summary, costs to {a['monthly'].index[-1]:%B %Y}." + note
    return h


def big_vendor(v):
    """True when the largest vendor takes at least 5% of spend and twice an equal share."""
    return bool(len(v)) and v.sum() > 0 and v.iloc[0] / v.sum() >= max(2 / len(v), 0.05)


def power_bi_table(a, note=""):
    """One small table to paste into the Power BI website. Each row fills only the columns of one chart, so simple
    sums give the dashboard numbers. Amber and blue bars are separate columns."""
    rows, rising = [], a["change"] is not None and (a.get("change_pct") or 0) >= 0.03
    for r in a["fc"].sort_values("over", ascending=False, na_position="last").to_dict("records"):
        has = pd.notna(r["over"])
        rows.append({"Project": r["Project"], "Budget": r["Budget"], "Actual to Date": r["Actual to Date"],
                     "Forecast": r["Forecast at Completion"], "Variance": r["over"],
                     "Over Budget": r["over"] if has and r["over"] > 0 else None,
                     "Under Budget": r["over"] if has and r["over"] <= 0 else None,
                     "Projects Over": int(has and r["over"] > 0),
                     "End Date": "" if pd.isna(r["End Date"]) else f"{pd.Timestamp(r['End Date']):%b %Y}"})
    for i, r in a["over"].iterrows():
        if r["Months Left"] > 0:
            rows.append({"Project": r["Project"], "Spend Now": r["Monthly Average"], "Spend Limit": r["needed"]})
    m = a["monthly"].tail(18)
    for i, (d, v) in enumerate(m.items()):
        late = rising and i >= len(m) - RECENT
        rows.append({"Month": f"{d:%b %Y}", "Month No": i + 1, "Latest Months" if late else "Earlier Months": v})
    if a["change"] is not None:
        for i, (c, v) in enumerate(a["Category"].items()):
            rows.append({"Category": c, "Main Rise" if rising and i == 0 else "Other Change": v})
    v = a["vendors"]
    big = big_vendor(v)
    for i, (n, x) in enumerate(v.head(10).items()):
        rows.append({"Vendor": n, "Top Vendor" if big and i == 0 else "Other Vendors": x})
    for i, (head, why) in enumerate(decisions(a), 1):
        rows.append({"Decision No": i, "Decision": head, "Why": why})
    rows += [{"Headline For": k, "Headline": t} for k, t in headlines(a, note).items()]
    rows[0]["Awaiting Review"] = a["review"]
    cols = ["Project", "Budget", "Actual to Date", "Forecast", "Variance", "Over Budget", "Under Budget", "Projects Over",
            "End Date", "Awaiting Review", "Spend Now", "Spend Limit", "Month", "Month No", "Earlier Months",
            "Latest Months", "Category", "Main Rise", "Other Change", "Vendor", "Top Vendor", "Other Vendors",
            "Decision No", "Decision", "Why", "Headline For", "Headline"]
    t = pd.DataFrame(rows).reindex(columns=cols)
    for c in t.select_dtypes("number"):
        t[c] = t[c].round().astype("Int64")
    return t


def power_bi_query(t):
    """The same table as a Power Query script. Pasting it into the Advanced editor replaces last month's data."""
    clean = lambda x: "" if pd.isna(x) else " ".join(str(x).replace("|", "/").replace("~", "-").split())
    lines = ["|".join(t.columns)] + ["|".join(clean(x) for x in r) for r in t.astype(object).itertuples(index=False)]
    data = "~".join(lines).replace("#(", "#(#)(").replace('"', '""')
    words = {"Project", "End Date", "Month", "Category", "Vendor", "Decision", "Why", "Headline For", "Headline"}
    cols = lambda text: "{" + ", ".join(f'"{c}"' for c in t.columns if (c in words) == text) + "}"
    return (f'let Source = Table.PromoteHeaders(Table.FromRows(List.Transform(Text.Split("{data}", "~"), each Text.Split(_, "|")))), '
            f'Typed = Table.TransformColumns(Source, List.Transform({cols(False)}, each {{_, (x) => if x = "" then null else '
            f'Number.From(x), type nullable number}}) & List.Transform({cols(True)}, each {{_, (x) => if x = "" then null else x, '
            f'type nullable text}})) in Typed')


# ---------- drawing ----------
def new_page(title, sub, source, page):
    fig = plt.figure(figsize=(19.2, 10.8), facecolor=PAGE)
    fig.text(0.018, 0.962, title, fontsize=25, fontweight="bold", color=INK, va="center")
    fig.text(0.018, 0.922, sub, fontsize=14, color=MUTED, va="center")
    fig.text(0.018, 0.017, source, fontsize=10.5, color=MUTED, va="center")
    fig.text(0.982, 0.017, str(page), fontsize=10.5, color=MUTED, va="center", ha="right")
    return fig


def card(fig, x, y, w, h, title=None, sub=None):
    fig.add_artist(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.006", fc="white", ec=LINE,
                                  lw=1.2, transform=fig.transFigure, zorder=0, mutation_aspect=1.78))
    if title:
        fig.text(x + 0.012, y + h - 0.031, title, fontsize=16, fontweight="bold", color=INK, va="center")
        fig.text(x + 0.012, y + h - 0.060, sub, fontsize=12, color=MUTED, va="center")


def axes(fig, x, y, w, h):
    ax = fig.add_axes((x, y, w, h), facecolor="none")
    for s in ax.spines.values():
        s.set_visible(False)
    ax.tick_params(length=0, labelsize=12.5, labelcolor=INK)
    return ax


def hbars(ax, labels, values, texts, hot, room=0.17):
    """Horizontal bars with labels, first item on top. room = space for the labels, as a share of the width."""
    y = range(len(values))[::-1]
    ax.barh(list(y), values, height=0.56, color=[AMBER if h else BLUE for h in hot])
    lo, hi = min(0, *values), max(0, *values)
    span = (hi - lo) or 1
    for i, v, t in zip(y, values, texts):
        ax.text(v + span * (0.012 if v >= 0 else -0.012), i, t, va="center", ha="left" if v >= 0 else "right",
                fontsize=12.5, color=INK)
    ax.set_xlim(lo - span * (room if lo < 0 else 0), hi + span * room)
    rows, need = len(values), 5                # few bars: keep them slim, at the top
    ax.set_ylim(-0.6 - max(0, need - rows), rows - 0.4)
    ax.set_yticks(list(y), [short(s) for s in labels])
    ax.set_xticks([])
    if lo < 0:
        ax.axvline(0, color=MUTED, lw=1)


def message(ax, words):
    ax.set_xticks([]), ax.set_yticks([])
    ax.text(0.5, 0.5, words, ha="center", va="center", fontsize=14, color=MUTED, transform=ax.transAxes)


def page_one(a, source):
    n_over, n = len(a["over"]), len(a["known"])
    pct = a["gap"] / a["budget"] if a["budget"] else 0
    head = headlines(a)
    fig = new_page(head["Page 1"], f"PMO executive summary · costs to {a['monthly'].index[-1]:%B %Y}", source, 1)

    kpis = [("Total Budget", money(a["budget"]), False), ("Actual to Date", money(a["actual"]), False),
            ("Forecast at Completion", money(a["forecast"]), False),
            ("Over Budget" if a["gap"] > 0 else "Under Budget", f"{money(abs(a['gap']))}  ({abs(pct):.0%})", a["gap"] > 0),
            ("Projects Over Budget", f"{n_over} of {n}", n_over > 0),
            ("Costs Awaiting Review", money(a["review"]), False)]
    w = (0.964 - 5 * 0.008) / 6
    for i, (label, value, hot) in enumerate(kpis):
        x = 0.018 + i * (w + 0.008)
        card(fig, x, 0.795, w, 0.095)
        fig.text(x + 0.010, 0.866, label, fontsize=12.5, color=MUTED, va="center")
        fig.text(x + 0.010, 0.826, value, fontsize=24, fontweight="bold", color=AMBER_TEXT if hot else INK, va="center")

    W, H, X2, Y1, Y2 = 0.478, 0.368, 0.504, 0.415, 0.037
    # 1 variance
    d = a["known"].sort_values("over", ascending=False).head(10)
    card(fig, 0.018, Y1, W, H, head["Overruns"], "Forecast at completion against budget. Amber = over budget")
    ax = axes(fig, 0.150, Y1 + 0.015, 0.335, H - 0.100)
    if len(d):
        hbars(ax, d["Project"], d["over"].tolist(),
              [f"{money(v, True)} ({v / b:+.0%})" if b else money(v, True) for v, b in zip(d["over"], d["Budget"])], d["over"] > 0, room=0.36)
    else:
        message(ax, "Add budgets to lookups/Projects.xlsx")

    # 2 required monthly spend
    o = a["over"][a["over"]["Months Left"] > 0].head(5)
    card(fig, X2, Y1, W, H, head["Monthly limit"],
         "Average monthly spend: latest 3 months (amber) against the most that still fits the budget (blue)")
    ax = axes(fig, X2 + 0.132, Y1 + 0.015, 0.335, H - 0.100)
    if len(o):
        hi = max(o["Monthly Average"].max(), o["needed"].max(), 1)
        for i, r in zip(range(len(o))[::-1], o.itertuples()):
            now, need = o.loc[r.Index, "Monthly Average"], r.needed
            ax.barh(i + 0.18, now, height=0.32, color=AMBER)
            ax.barh(i - 0.18, need, height=0.32, color=BLUE)
            ax.text(now + hi * .012, i + .18, money(now), va="center", fontsize=12.5, color=INK)
            cut = f"  ({need / now - 1:+.0%})" if now > 0 else ""
            ax.text(need + hi * .012, i - .18, money(need) + cut, va="center", fontsize=12.5, color=INK)
        ax.set_yticks(range(len(o))[::-1], [short(s) for s in o["Project"]])
        ax.set_xlim(0, hi * 1.2), ax.set_ylim(-0.6, len(o) - 0.4), ax.set_xticks([])
    else:
        message(ax, "Every project with time left fits its budget" if n else "Add budgets to lookups/Projects.xlsx")

    # 3 monthly trend
    m, up = a["monthly"].tail(18), a["change"] is not None and a.get("change_pct") is not None
    rising = up and a["change_pct"] >= 0.03
    card(fig, 0.018, Y2, W, H, head["Monthly trend"], f"Total cost per month. The latest {RECENT} months are compared with the average before them")
    ax = axes(fig, 0.030, Y2 + 0.040, W - 0.024, H - 0.130)
    hot = [rising and i >= len(m) - RECENT for i in range(len(m))]
    ax.bar(range(len(m)), m.values, width=0.62, color=[AMBER if h else BLUE for h in hot])
    hi = max(m.max(), 1)
    for i, v in enumerate(m.values):
        ax.text(i, max(v, 0) + hi * .02, money(v), ha="center", fontsize=11.5 if len(m) <= 12 else 9, color=INK)
    ax.set_xticks(range(len(m)), [f"{d:%b}" + (f"\n{d:%Y}" if i == 0 or d.month == 1 else "") for i, d in enumerate(m.index)])
    ax.set_yticks([]), ax.set_ylim(min(0, m.min() * 1.1), hi * 1.12)

    # 4 what changed
    ax = axes(fig, X2 + 0.150, Y2 + 0.015, 0.317, H - 0.100)
    if up:
        d = a["Category"]
        d = d.reindex(d.abs().sort_values(ascending=False).index).head(8).sort_values(ascending=False)
        card(fig, X2, Y2, W, H, head["What changed"], f"Change in average monthly spend by category, latest {RECENT} months against before")
        hbars(ax, d.index, d.tolist(), [money(v, True) for v in d], [rising and i == 0 for i in range(len(d))])
    else:
        card(fig, X2, Y2, W, H, head["What changed"], "Not enough months yet to show a change")
        message(ax, f"Needs at least {RECENT * 2} months of costs")
    return fig


def page_two(a, source):
    v, head = a["vendors"], headlines(a)
    fig = new_page(head["Page 2"],
                   "Where to act, and what each choice costs", source, 2)
    W, X2, Y, H = 0.350, 0.376, 0.037, 0.853
    top = v.head(10)
    stand_out = big_vendor(v)
    card(fig, 0.018, Y, W, H, head["Vendors"], f"Cost to date, largest {len(top)} of {count(len(v), 'vendor')}")
    ax = axes(fig, 0.125, Y + 0.02, W - 0.112, H - 0.110)
    hbars(ax, top.index, top.tolist(), [money(x) for x in top], [stand_out and i == 0 for i in range(len(top))])

    w = 0.982 - X2
    card(fig, X2, 0.440, w, 0.450, "Project outlook", "Largest overrun first. Amber = over budget")
    cols = [("Project", 0.012, "left"), ("Budget", .235, "right"), ("Actual", .315, "right"), ("Forecast", .400, "right"),
            ("Over / (under)", .497, "right"), ("End date", .590, "right")]
    d = a["fc"].sort_values("over", ascending=False, na_position="last").head(9)
    for name, dx, ha in cols:
        fig.text(X2 + dx, 0.795, name, fontsize=12.5, color=MUTED, ha=ha, va="center")
    step = min(0.052, 0.335 / max(len(d), 1))
    for i, r in enumerate(d.itertuples(index=False)):
        r = dict(zip(d.columns, r))
        y = 0.752 - i * step
        fig.add_artist(plt.Line2D([X2 + .012, X2 + .592], [y + step / 2] * 2, color=LINE, lw=1, transform=fig.transFigure))
        over = r["over"]
        gap = "no budget" if pd.isna(over) else money(over) if over > 0 else f"({money(-over)})"
        vals = [short(r["Project"], 22), "–" if pd.isna(r["Budget"]) else money(r["Budget"]), money(r["Actual to Date"]),
                money(r["Forecast at Completion"]), gap,
                "–" if pd.isna(r["End Date"]) else f"{pd.Timestamp(r['End Date']):%b %Y}"]
        for (name, dx, ha), val in zip(cols, vals):
            hot = name == "Over / (under)" and not pd.isna(over) and over > 0
            fig.text(X2 + dx, y, val, fontsize=13.5, ha=ha, va="center", color=AMBER_TEXT if hot else INK,
                     fontweight="bold" if hot or name == "Project" else "normal")

    card(fig, X2, Y, w, 0.388, "Decisions", "Worked out from the forecast. Confirm causes with project leads first")
    acts = decisions(a)
    for i, (head, why) in enumerate(acts[:4]):
        y = 0.330 - i * 0.072
        fig.text(X2 + .022, y - .010, str(i + 1), fontsize=20, fontweight="bold", color=AMBER_TEXT, ha="center", va="center")
        fig.text(X2 + .042, y, head, fontsize=14.5, fontweight="bold", color=INK, va="center")
        fig.text(X2 + .042, y - .026, why, fontsize=12.5, color=MUTED, va="center")
    return fig


def make(out, costs, fc, review, note=""):
    """costs: Month, Category, Vendor Name, Amount. fc: the forecast table. review: amount awaiting review."""
    out = Path(out)
    a = analyse(costs, fc, review)
    source = "Source: PMO cost tool, clean costs only. Forecast = actual + average of latest 3 months x months left + adjustments." + note
    pages = [page_one(a, source), page_two(a, source)]
    with PdfPages(out / "Executive dashboard.pdf") as pdf:
        for i, fig in enumerate(pages, 1):
            pdf.savefig(fig, facecolor=PAGE)
            fig.savefig(out / f"Executive dashboard {i}.png", dpi=130, facecolor=PAGE)
            plt.close(fig)
    (out / "powerbi").mkdir(exist_ok=True)
    (out / "powerbi" / "Power BI query.txt").write_text(power_bi_query(power_bi_table(a, note)), encoding="utf-8")
    return a
