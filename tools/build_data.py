"""Build data.json for the Toviva web dashboard from the Power BI Data folder.

Usage: python3 build_data.py <Data folder> <output data.json> [--actuals-through "18 Dec 2026"]
Reads the same Excel files Power BI reads, so both dashboards show the same numbers.
"""
import datetime as dt
import glob
import json
import os
import sys

import openpyxl


def rows(path, sheet=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [str(h).strip() if h is not None else f"c{i}" for i, h in enumerate(next(it))]
    out = []
    for r in it:
        if all(v is None for v in r):
            continue
        out.append({h: clean(v) for h, v in zip(head, r)})
    return out


def clean(v):
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, str):
        v = v.strip()
        if v.startswith("#") and v.endswith("!"):  # Excel errors such as #VALUE!
            return None
    return v


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def latest(folder, prefix):
    files = sorted(f for f in glob.glob(os.path.join(folder, prefix + "_20*.xlsx")) if not os.path.basename(f).startswith("~$"))
    return files


def main():
    data_dir, out = sys.argv[1], sys.argv[2]
    through = None
    if "--actuals-through" in sys.argv:
        through = sys.argv[sys.argv.index("--actuals-through") + 1]
    m = os.path.join(data_dir, "Master", "Toviva_Master.xlsx")

    d = {}
    d["hierarchy"] = rows(m, "Hierarchy")
    d["products"] = rows(m, "Products")
    d["stockists"] = rows(m, "Stockists")
    d["hqs"] = rows(m, "Headquarters")
    d["regions"] = rows(m, "Regions")
    d["employees"] = rows(m, "Employees")

    def stack(prefix, keep):
        allr = []
        for f in latest(os.path.join(data_dir, prefix), prefix):
            for r in rows(f):
                allr.append({k: r.get(k) for k in keep})
        return allr

    d["sss"] = stack("SSS", ["Month", "Stockist_Code", "Product_Code", "Opening_Units", "Opening_Value", "Primary_Units",
                             "Primary_Value", "Secondary_Units", "Secondary_Value", "Closing_Units", "Closing_Value"])
    d["collection"] = stack("Collection", ["Month", "HQ", "Collection_Value", "Collection_Target", "Outstanding"])
    d["plan"] = [r for r in stack("Plan", ["Month", "HQ", "Metric", "Period", "Plan_Value"]) if num(r["Plan_Value"])]
    d["planActual"] = [r for r in stack("PlanActual", ["Month", "HQ", "Metric", "Period", "Actual_Value"]) if num(r["Actual_Value"]) is not None]
    d["target"] = stack("Target", ["Month", "HQ", "Primary_Target", "Secondary_Target", "Collection_Target"])
    d["tmPlan"] = [r for r in stack("TMPlan", ["Month", "TM", "HQ", "ABM", "Metric", "Period", "Value"]) if num(r["Value"])]
    d["vacancy"] = stack("Vacancy", ["Snapshot_Date", "PositionID", "Sanctioned", "Filled", "Vacant"])
    doc = []
    for f in sorted(glob.glob(os.path.join(data_dir, "Doctor", "DoctorRx_20*.xlsx"))):
        doc += rows(f)
    d["doctor"] = doc
    val = sorted(glob.glob(os.path.join(data_dir, "Validation", "Validation_20*.xlsx")))
    d["validation"] = {"totals": rows(val[-1], "Totals"), "issues": rows(val[-1], "Discrepancies")} if val else {"totals": [], "issues": []}

    comp = os.path.join(os.path.dirname(os.path.abspath(out)), "company.json")
    d["company"] = json.load(open(comp)) if os.path.exists(comp) else {"states": [], "offices": []}

    now = dt.datetime.now(dt.timezone(dt.timedelta(hours=5, minutes=30)))
    d["meta"] = {
        "updated": now.strftime("%d %b %Y, %I:%M %p IST"),
        "actualsThrough": through,
    }
    with open(out, "w") as fh:
        json.dump(d, fh, separators=(",", ":"))
    print("rows:", {k: len(v) for k, v in d.items() if isinstance(v, list)})


if __name__ == "__main__":
    main()
