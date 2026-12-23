"""Creates MADE-UP input files with known mistakes planted in them.

Every code, vendor, project and amount is invented. From September, construction costs jump on two
projects, mostly from one vendor, so the dashboard has something to find. planted.json records what was
planted, so the tests can check that the tool finds exactly that.
Usage: python make_demo_data.py [folder]     (default: ./input)
"""
import json
import random
import sys
from datetime import date, datetime
from pathlib import Path

import pandas as pd

PROJECTS = [  # name, type, company code, site, budget, end date
    ("Demo Wind North", "Wind", "9001", "Site A", 66_000_000, date(2027, 6, 30)),
    ("Demo Wind Ridge", "Wind", "9002", "Site B", 60_000_000, date(2027, 3, 31)),
    ("Demo Wind Coast", "Wind", "9003", "Site C", 92_000_000, date(2027, 9, 30)),
    ("Demo Solar Plains", "Solar", "9004", "Site D", 58_000_000, date(2027, 2, 28)),
    ("Demo Solar Mesa", "Solar", "9005", "Site E", 66_000_000, date(2027, 5, 31)),
    ("Demo Solar Valley", "Solar", "9006", "Site F", 84_000_000, date(2027, 8, 31)),
]
CATEGORIES = ["Transmission Development", "Engineering", "Construction", "Equipment",
              "Permitting", "Land"]


HOT = ("Demo Wind Coast", "Demo Solar Valley")


def main(folder, n_rows=40_000):
    rnd = random.Random(7)
    folder = Path(folder)
    costs, lookups = folder / "costs", folder / "lookups"
    costs.mkdir(parents=True, exist_ok=True)
    lookups.mkdir(parents=True, exist_ok=True)

    wbs = []
    for i in range(199):
        name, kind, company, *_ = PROJECTS[i % 6]
        cat = CATEGORIES[(i // 6) % 6]
        wbs.append({"WBS": f"{kind[0]}{company}-{i + 1:03d}", "WBS Name": f"{cat} {i // 36 + 1}",
                    "Category": cat, "Project": name, "_company": company})
    vendors = [{"Vendor No": f"{700000 + i}", "Vendor Name": f"Demo Vendor {i + 1:02d}"} for i in range(40)]
    hot = lambda w: w["Project"] in HOT and w["Category"] == "Construction"
    pos = [{"po": f"{4500000 + i}", "wbs": rnd.choice(wbs), "vendor": rnd.choice(vendors)["Vendor No"]}
           for i in range(3000)]
    for p in pos:
        if hot(p["wbs"]) and rnd.random() < .7:
            p["vendor"] = "700006"

    def sap_row(i):
        po = rnd.choice(pos)
        day = datetime(2026, rnd.randint(1, 11), rnd.randint(1, 28))
        jump = 3.2 if hot(po["wbs"]) and day.month >= 9 else 1
        return {"Company Code": po["wbs"]["_company"], "Document No": f"{5100000000 + i // 3}",
                "Line": f"{i % 3 + 1:03d}", "Posting Date": day,
                "WBS Element": po["wbs"]["WBS"], "Vendor": po["vendor"].zfill(10),
                "PO Number": po["po"] if rnd.random() > .1 else None,
                "PPA Ref": f"PPA-{po['wbs']['_company']}",
                "Amount": round(jump * rnd.lognormvariate(8.4, .9) * (-1 if rnd.random() < .02 else 1), 2),
                "Description": "Made-up cost"}

    sap = [sap_row(i) for i in range(n_rows)]
    # Pick separate victims for each planted problem; dept copies need a PO used only once here.
    with_po, seen = [], set()
    for i in rnd.sample(range(n_rows), n_rows):
        if sap[i]["PO Number"] and sap[i]["PO Number"] not in seen:
            seen.add(sap[i]["PO Number"])
            with_po.append(i)
    take = lambda n: [with_po.pop() for _ in range(n)]

    for i in take(12):
        sap[i]["WBS Element"] = "X9999-404"
    for n, i in enumerate(take(5)):
        sap[i]["Amount" if n < 3 else "Posting Date"] = "TBC"

    extra = []
    for i in take(320):                       # same SAP line exported twice, formatted differently
        r = dict(sap[i])
        r["PO Number"] = f"PO-{r['PO Number']} "
        r["Vendor"] = int(r["Vendor"])
        r["Posting Date"] = r["Posting Date"].strftime("%d.%m.%Y")
        extra.append(r)
    for i in take(15):                        # same SAP line, different amount
        extra.append({**sap[i], "Amount": round(sap[i]["Amount"] + 100, 2)})

    def dept(i, **change):                    # department files: other headers, no SAP document number
        r = {**sap[i], **change}
        return {"Cost Date": r["Posting Date"], "Co Code": r["Company Code"], "WBS Code": r["WBS Element"],
                "Vendor No": r["Vendor"], "PO": r["PO Number"], "Cost": r["Amount"], "Notes": "Department entry"}

    eng = [dept(i) for i in take(60)]
    eng += [dept(i, Amount=round(sap[i]["Amount"] + 55, 2)) for i in take(10)]
    con = [dept(i, **{"PO Number": f"88{n:05d}"}) for n, i in enumerate(take(20))]
    con += [dept(i, **{"PO Number": None}) for i in take(3)]
    for n, i in enumerate(take(8)):           # both departments claim the same PO
        eng.append(dept(i, **{"PO Number": f"99{n:05d}"}))
        con.append(dept(i, **{"PO Number": f"99{n:05d}"}))

    rnd.shuffle(extra)
    pd.DataFrame(sap + extra).to_excel(costs / "SAP export.xlsx", index=False)
    pd.DataFrame(eng).to_excel(costs / "Engineering.xlsx", index=False)
    pd.DataFrame(con).to_excel(costs / "Construction.xlsx", index=False)

    w = pd.DataFrame(wbs).drop(columns="_company")
    for kind in ("Wind", "Solar"):
        w[w["WBS"].str.startswith(kind[0])].to_excel(lookups / f"WBS-{kind}.xlsx", index=False)
    pd.DataFrame([{"Company Code": p[2], "Company Name": f"{p[0]} LLC", "Site": p[3]} for p in PROJECTS]
                 ).to_excel(lookups / "Company codes.xlsx", index=False)
    pd.DataFrame(vendors).to_excel(lookups / "Vendor List.xlsx", index=False)
    pd.DataFrame([{"Project": p[0], "Budget": p[4], "End Date": datetime(p[5].year, p[5].month, p[5].day),
                   "Adjustment": 1_500_000 if p[0] == "Demo Wind Coast" else 0,
                   "Adjustment Reason": "Example: late turbine delivery" if p[0] == "Demo Wind Coast" else None}
                  for p in PROJECTS]).to_excel(lookups / "Projects.xlsx", index=False)

    planted = {"raw_rows": len(sap) + len(extra) + len(eng) + len(con),
               "removed": {"Same SAP document line": 320, "Already in SAP": 60},
               "review": {"Same SAP document line, details differ": 15, "Same PO, WBS and month, details differ": 10,
                          "Same PO in two department files": 8, "Code not in lookup": 12,
                          "Unreadable amount": 3, "Unreadable date": 2, "No document or PO number": 3}}
    (folder / "planted.json").write_text(json.dumps(planted, indent=2))
    return planted


if __name__ == "__main__":
    here = Path(__file__).parent
    print(main(sys.argv[1] if len(sys.argv) > 1 else here / "input"))
