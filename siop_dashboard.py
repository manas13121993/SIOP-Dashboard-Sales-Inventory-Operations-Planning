#!/usr/bin/env python3
"""
SIOP Dashboard Builder  (Vertiv - CY25 / CY26 / CY27 Sales, Inventory & Operations Planning)
==========================================================================================

What it does
------------
1. Reads the SIOP workbook (works on hidden sheets too).
2. Builds ONE structured master table (Year, Month, Business Unit, Product, Demand / Supply /
   Shipment, Revenue, Trade / Interco, Opening & Closing SIT, Deductions, Quarter, Half-year,
   Data Type, Hierarchy Level ...).
3. Applies the data-quality rules from the brief:
     * NO double counting  - parent (L2) rows and sub-product (L3) rows are both kept in the master
                             table, but only L2 rows carry Include_In_Totals = 1. All dashboard
                             totals use L2 rows only. Total / sub-total rows from the workbook
                             are dropped and rebuilt.
     * Quantity and value are kept in SEPARATE columns (never added together).
     * Plan vs Actual is labelled per month from the header of each monthly sheet
       ("... Actuals" -> Actual, "... Plan"/"... Revenue" -> Plan).
     * Units are standardised: every financial figure is INR Lakh (L) in the master table;
       dashboards show INR Crore (1 Cr = 100 L), matching the 'Exe Summ' sheet.
4. Runs reconciliation checks against the workbook's own totals.
5. Writes   SIOP_master_data.xlsx / .csv   and   SIOP_Dashboard.html  (self-contained, no internet needed).

Usage
-----
    pip install pandas openpyxl
    python siop_dashboard.py  "CY 27 EPH_Dec_11+1_SIOP_29 Nov.xlsx"  --out ./output

Open the generated SIOP_Dashboard.html in any browser. Re-run the script whenever the workbook is refreshed.
"""
import argparse, json, os, re, sys, warnings
from datetime import datetime

import pandas as pd
import openpyxl

warnings.filterwarnings("ignore")

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
YEARS = [2025, 2026, 2027]
MONTHLY_SHEETS = {
    2025: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
    2026: [m + " 26" for m in MONTHS],
    2027: [m + " 27" if m != "Sep" else "Sept 27" for m in MONTHS],
}
CY_SHEETS = {2025: "CY 25", 2026: "CY 26", 2027: "CY 27"}
# column blocks on the CY sheets (1-based): demand / supply / shipments
CY_BLOCKS = {"Demand": 3, "Supply": 17, "Shipment": 31}

BU_MAP = {
    "Thermal Management": "Thermal Management",
    "Power Management": "Power Management",
    "Power Train": "Power Management",       # 'Power Train' is the CY27 label for Power Management
    "IT Systems": "IT Systems",
    "Infra Solutions": "Infra Solutions",
    "Service Core": "Service",
    "Service SFN Transfer": "Service",
}


# --------------------------------------------------------------------------- helpers
def clean(v):
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v).replace("\xa0", " ")).strip()


def norm(v):
    return clean(v).lower()


def num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def walk_rows(ws, first_row, last_row):
    """Yield (row_no, bu, l2, l3, level) for every data row, skipping all total / sub-total rows."""
    bu = l2 = None
    for r in range(first_row, last_row + 1):
        a, b = clean(ws.cell(r, 1).value), clean(ws.cell(r, 2).value)
        if a == "Grand Total" or b == "LoB":          # monthly sheets: LoB summary table starts here
            break
        if "total" in a.lower() or ("total" in b.lower() and not a and not b.startswith("-")):
            bu = l2 = None                              # parent totals are rebuilt, never summed
            continue
        if not a and not b:
            continue
        if a in BU_MAP:
            bu = BU_MAP[a]
            if not b:                                   # e.g. 'Infra Solutions', 'Service Core' (name in col A)
                l2 = a
                yield r, bu, l2, "", "L2"
                continue
        if b in ("Service Core", "Service SFN Transfer"):
            bu = "Service"
        if b.startswith("-"):                           # sub-product (L3)
            if bu and l2:
                yield r, bu, l2, b.lstrip("-").strip(), "L3"
            continue
        if b:
            if b == "Regional Product (Wind)":
                bu = "Power Management"
            l2 = b
            if bu:
                yield r, bu, l2, "", "L2"


def find_blocks(ws):
    """Locate the quantity block and value block of a CY sheet from their header rows."""
    heads = [r for r in range(1, ws.max_row + 1) if clean(ws.cell(r, 1).value) == "Business Unit (L1)"]
    blocks = []
    for i, h in enumerate(heads):
        title = clean(ws.cell(h - 1, 3).value).lower()
        end = (heads[i + 1] - 2) if i + 1 < len(heads) else ws.max_row
        blocks.append(("value" if "value" in title else "qty", h + 1, end))
    return blocks


# --------------------------------------------------------------------------- parsing
def parse_cy(wb, year):
    """Demand / Supply / Shipments (quantity + value) by month from the CY sheet."""
    ws = wb[CY_SHEETS[year]]
    out = {}
    for kind, r0, r1 in find_blocks(ws):
        for r, bu, l2, l3, level in walk_rows(ws, r0, r1):
            for metric, c0 in CY_BLOCKS.items():
                for mi in range(12):
                    v = num(ws.cell(r, c0 + mi).value)
                    key = (year, mi + 1, bu, l2, l3)
                    d = out.setdefault(key, {"Level": level})
                    if v is not None:
                        d[f"{metric}_{'Val' if kind == 'value' else 'Qty'}"] = v
    return out


def parse_monthly(wb, year):
    """Revenue, Trade / Interco, SIT and Deductions from each monthly sheet."""
    out, dtypes = {}, {}
    for mi, sh in enumerate(MONTHLY_SHEETS[year]):
        ws = wb[sh]
        hdr = {clean(ws.cell(1, c).value): c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
        col = {}
        for h, c in hdr.items():
            hl = h.lower()
            if "shipments" in hl:
                col["ship"] = c
            elif hl == "opening sit":
                col["open"] = c
            elif hl == "closing sit":
                col["close"] = c
            elif hl == "deductions":
                col["ded"] = c
            elif hl == "trade revenue":
                col["trade"] = c
            elif hl == "interco revenue":
                col["interco"] = c
            elif re.search(r"(actuals|plan|revenue)$", hl) and not any(x in hl for x in ("variance", "trade", "interco", "ideal", "siop")):
                if "rev" not in col:
                    col["rev"] = c
                    dtypes[(year, mi + 1)] = "Actual" if hl.endswith("actuals") else "Plan"
        for r, bu, l2, l3, level in walk_rows(ws, 2, ws.max_row):
            g = lambda k: num(ws.cell(r, col[k]).value) if k in col else None
            out[(year, mi + 1, bu, l2, l3)] = {
                "Level": level, "Shipment_Val_M": g("ship"), "Opening_SIT": g("open"), "Closing_SIT": g("close"),
                "Deductions": g("ded"), "Revenue": g("rev"), "Trade_Revenue": g("trade"), "Interco_Revenue": g("interco"),
            }
    return out, dtypes


def build_master(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    cy, mo, dtypes = {}, {}, {}
    for y in YEARS:
        cy.update(parse_cy(wb, y))
        m, d = parse_monthly(wb, y)
        mo.update(m)
        dtypes.update(d)
    # match monthly rows to CY rows on normalised names
    def nk(k):
        return (k[0], k[1], k[2], norm(k[3]), norm(k[4]))
    cyn = {nk(k): (k, v) for k, v in cy.items()}
    mon = {nk(k): (k, v) for k, v in mo.items()}
    rows, unmatched_m, unmatched_cy = [], 0, 0
    for k in sorted(set(cyn) | set(mon), key=lambda x: (x[0], x[1], x[2], x[3], x[4])):
        kc, vc = cyn.get(k, (None, {}))
        km, vm = mon.get(k, (None, {}))
        if not vc:
            unmatched_m += 1
        if not vm:
            unmatched_cy += 1
        base = kc or km
        y, m, bu, l2, l3 = base
        level = (vc or vm).get("Level", "L2")
        rows.append({
            "Year": y, "Month": MONTHS[m - 1], "Month_No": m, "Business Unit": bu, "Product": l2,
            "Sub Product": l3, "Product Hierarchy Level": level,
            "Parent Product": l2 if level == "L3" else "",
            "Include_In_Totals": 1 if level == "L2" else 0,
            "Demand Qty": vc.get("Demand_Qty"), "Supply Qty": vc.get("Supply_Qty"), "Shipment Qty": vc.get("Shipment_Qty"),
            "Demand Value (INR L)": vc.get("Demand_Val"), "Supply Value (INR L)": vc.get("Supply_Val"),
            "Shipment Value (INR L)": vc.get("Shipment_Val") if vc.get("Shipment_Val") is not None else vm.get("Shipment_Val_M"),
            "Revenue (INR L)": vm.get("Revenue"), "Trade Revenue (INR L)": vm.get("Trade_Revenue"),
            "Intercompany Revenue (INR L)": vm.get("Interco_Revenue"),
            "Opening SIT": vm.get("Opening_SIT"), "Closing SIT": vm.get("Closing_SIT"), "Deductions": vm.get("Deductions"),
            "Quarter": f"Q{(m - 1) // 3 + 1}", "Half Year": "H1" if m <= 6 else "H2",
            "Data Type": dtypes.get((y, m), "Plan"),
        })
    df = pd.DataFrame(rows)
    df["Supply Gap Value (INR L)"] = df["Supply Value (INR L)"] - df["Demand Value (INR L)"]
    df["Supply Coverage %"] = (df["Supply Value (INR L)"] / df["Demand Value (INR L)"] * 100).where(df["Demand Value (INR L)"] > 0)
    return wb, df, {"unmatched_monthly_only": unmatched_cy, "unmatched_cy_only": unmatched_m}


# --------------------------------------------------------------------------- reconciliation
def reconcile(wb, df):
    """Compare master-table totals with totals printed in the workbook."""
    res = []
    l2 = df[df["Include_In_Totals"] == 1]
    # 1. CY27 revenue vs 'Exe Summ EPH CY27' (INR Crore)
    es = wb["Exe Summ EPH CY27"]
    es_total_cr = num(es["N33"].value)
    m_total_cr = l2[l2.Year == 2027]["Revenue (INR L)"].sum() / 100
    res.append(("CY27 total revenue (INR Cr)", "Exe Summ EPH CY27!N33", es_total_cr, m_total_cr))
    for mi in range(12):
        es_m = num(es.cell(33, 2 + mi).value)
        mm = l2[(l2.Year == 2027) & (l2.Month_No == mi + 1)]["Revenue (INR L)"].sum() / 100
        res.append((f"CY27 {MONTHS[mi]} revenue (INR Cr)", f"Exe Summ EPH CY27 row 33", es_m, mm))
    # 2. CY27 shipments vs CY sheet G Total row (INR L)
    ws = wb["CY 27"]
    for mi in (0, 5, 11):
        src = num(ws.cell(137, 31 + mi).value)
        mm = l2[(l2.Year == 2027) & (l2.Month_No == mi + 1)]["Shipment Value (INR L)"].sum()
        res.append((f"CY27 {MONTHS[mi]} shipments (INR L)", "CY 27 row 137 (G Total)", src, mm))
    # 3. CY27 Q1 revenue vs 'Q1 27' sheet 'Total' row (INR L)
    q1 = wb["Q1 27"]
    src = num(q1["F91"].value)
    mm = l2[(l2.Year == 2027) & (l2.Quarter == "Q1")]["Revenue (INR L)"].sum()
    res.append(("CY27 Q1 revenue (INR L)", "Q1 27!F91 (LoB 'Total')", src, mm))
    out = pd.DataFrame(res, columns=["Check", "Source cell", "Workbook value", "Master table value"])
    out["Difference"] = out["Master table value"] - out["Workbook value"]
    out["Diff %"] = out["Difference"] / out["Workbook value"] * 100
    out["Status"] = out["Diff %"].abs().apply(lambda x: "OK" if x < 0.05 else "Review")
    return out


# --------------------------------------------------------------------------- outputs
DATA_DICTIONARY = [
    ("Year / Month / Quarter / Half Year", "Calendar attributes. Calendar year, Jan-Dec."),
    ("Business Unit", "L1: Thermal Management, Power Management ('Power Train' in CY27 sheet), IT Systems, Infra Solutions, Service."),
    ("Product / Sub Product", "Product = L2 line (e.g. Direct Expansion). Sub Product = L3 (e.g. PDX) - blank on L2 rows."),
    ("Product Hierarchy Level", "L2 (parent product line) or L3 (sub-product). Workbook total rows are removed."),
    ("Include_In_Totals", "1 = L2 row (use for every total). 0 = L3 row (drill-down only). Prevents double counting."),
    ("Demand / Supply / Shipment Qty", "Unit quantities from the '(Quantity)' blocks of CY sheets. CY27 quantity blocks are almost empty in the workbook."),
    ("Demand / Supply / Shipment Value (INR L)", "Values from the '(Value in lacs)' blocks of CY sheets, INR Lakh. Used for all dashboard gap analysis."),
    ("Revenue (INR L)", "'<Month> Plan / Actuals / Revenue' column of the monthly sheets, INR Lakh."),
    ("Trade / Intercompany Revenue (INR L)", "Trade Revenue and Interco Revenue columns of monthly sheets (not available for CY25)."),
    ("Opening / Closing SIT, Deductions", "From monthly sheets, as reported (stock-in-transit and deductions; do not sum SIT across months)."),
    ("Data Type", "Actual if the monthly sheet header says 'Actuals', otherwise Plan (header says Plan / Revenue)."),
    ("Supply Gap Value", "Supply - Demand (INR L). Negative = shortage."),
    ("Supply Coverage %", "Supply / Demand x 100."),
]


def write_master(df, recon, out_dir):
    xlsx = os.path.join(out_dir, "SIOP_master_data.xlsx")
    with pd.ExcelWriter(xlsx, engine="openpyxl") as xw:
        df.drop(columns=["Month_No"]).to_excel(xw, sheet_name="Master_Data", index=False)
        recon.to_excel(xw, sheet_name="Reconciliation", index=False)
        pd.DataFrame(DATA_DICTIONARY, columns=["Field", "Definition"]).to_excel(xw, sheet_name="Data_Dictionary", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            for c in ws.columns:
                ws.column_dimensions[c[0].column_letter].width = min(40, max(10, len(str(c[0].value)) + 2))
    df.drop(columns=["Month_No"]).to_csv(os.path.join(out_dir, "SIOP_master_data.csv"), index=False)
    return xlsx


def build_payload(df):
    l2 = df[df["Include_In_Totals"] == 1].copy()
    rows = []
    for _, r in l2.iterrows():
        g = lambda k: 0 if pd.isna(r[k]) else round(float(r[k]), 3)
        rows.append({
            "y": int(r["Year"]), "m": int(r["Month_No"]), "bu": r["Business Unit"], "p": r["Product"], "dt": r["Data Type"],
            "dv": g("Demand Value (INR L)"), "sv": g("Supply Value (INR L)"), "hv": g("Shipment Value (INR L)"),
            "rev": g("Revenue (INR L)"), "tr": g("Trade Revenue (INR L)"), "ic": g("Intercompany Revenue (INR L)"),
            "ded": g("Deductions"), "os": g("Opening SIT"), "cs": g("Closing SIT"),
        })
    return {"rows": rows, "generated": datetime.now().strftime("%d %b %Y %H:%M")}


def write_html(payload, out_dir):
    tpl = HTML_TEMPLATE
    html = tpl.replace("/*__DATA__*/null", json.dumps(payload, separators=(",", ":")))
    p = os.path.join(out_dir, "SIOP_Dashboard.html")
    with open(p, "w", encoding="utf-8") as fh:
        fh.write(html)
    return p


def main(src, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    print(f"Reading {src} ...")
    wb, df, info = build_master(src)
    recon = reconcile(wb, df)
    write_master(df, recon, out_dir)
    html = write_html(build_payload(df), out_dir)
    l2 = df[df.Include_In_Totals == 1]
    print(f"Master table : {len(df):,} rows ({len(l2):,} L2 rows used for totals, {len(df) - len(l2):,} L3 drill-down rows)")
    print("Match report :", info)
    print(recon.to_string(index=False, float_format=lambda x: f"{x:,.2f}"))
    print("Dashboard    :", html)
    return df, recon


HTML_TEMPLATE = r"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>SIOP Dashboard – CY25 / CY26 / CY27</title>
<style>
:root{--bg:#f4f4f4;--card:#fff;--ink:#1c2433;--mut:#64748b;--line:#e3e8ef;--navy:#333333;--acc:#FE5B1B;--red:#C62828;--amb:#F2A900;--grn:#1a9850}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 "Segoe UI",system-ui,-apple-system,Arial,sans-serif;background:var(--bg);color:var(--ink)}
header{background:linear-gradient(120deg,#2b2b2b,#4a4a4a);border-bottom:5px solid #FE5B1B;color:#fff;padding:14px 24px 0}
header h1{margin:0;font-size:20px;font-weight:650}header h1{display:flex;align-items:center;gap:12px}header .lg-v{height:38px;width:38px;flex:none}header .wm{font-weight:800;letter-spacing:.14em;font-size:20px;color:#fff}header .wm+span{font-weight:400;opacity:.85;font-size:17px;padding-left:12px;border-left:2px solid #FE5B1B}header .sub{opacity:.75;font-size:12px;margin-top:2px}
.bar{display:flex;flex-wrap:wrap;gap:14px;align-items:center;margin:12px 0 10px}
.seg{display:inline-flex;background:rgba(255,255,255,.12);border-radius:8px;overflow:hidden}
.seg button{background:none;border:0;color:#fff;padding:6px 14px;cursor:pointer;font:inherit;opacity:.8}
.seg button.on{background:#fff;color:var(--navy);opacity:1;font-weight:600}
.bar label{font-size:12px;opacity:.85;display:flex;align-items:center;gap:6px}
.bar select{padding:5px 8px;border-radius:6px;border:0;font:inherit}
.tabs{display:flex;gap:2px;flex-wrap:wrap}
.tabs button{background:rgba(255,255,255,.08);border:0;color:#fff;padding:9px 16px;cursor:pointer;font:inherit;border-radius:8px 8px 0 0;opacity:.8}
.tabs button.on{background:var(--bg);color:var(--navy);opacity:1;font-weight:650}
main{padding:18px 24px 40px;max-width:1500px;margin:auto}
.grid{display:grid;gap:14px}.g2{grid-template-columns:repeat(auto-fit,minmax(460px,1fr))}.g3{grid-template-columns:repeat(auto-fit,minmax(300px,1fr))}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin-bottom:14px}
.kpi{background:var(--card);border-radius:10px;padding:12px 14px;border:1px solid var(--line);border-left:4px solid var(--acc)}
.kpi .l{font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:var(--mut)}
.kpi .v{font-size:22px;font-weight:700;margin-top:2px}.kpi .s{font-size:11.5px;color:var(--mut)}
.kpi.red{border-left-color:var(--red)}.kpi.red .v{color:var(--red)}.kpi.grn{border-left-color:var(--grn)}.kpi.amb{border-left-color:var(--amb)}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px;min-width:0}
.card h3{margin:0 0 2px;font-size:14.5px}.card .d{color:var(--mut);font-size:12px;margin-bottom:8px}
.chart{width:100%;height:auto}.chart text{fill:#52607a;font-size:11px}.chart .gl{stroke:#e6e6e6}
.lg{display:flex;flex-wrap:wrap;gap:12px;font-size:12px;margin-top:4px}.lg i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:5px}
.hint{background:#fff8e6;border:1px solid #f5dfa1;border-radius:8px;padding:8px 12px;font-size:12.5px;margin-bottom:12px}
.read{background:#fff3ec;border:1px solid #ffd2b9;border-radius:10px;padding:10px 16px;margin-bottom:14px}
.read b.t{display:block;color:var(--navy);margin-bottom:3px}.read ul{margin:0;padding-left:18px}.read li{margin:2px 0}
table.t{border-collapse:collapse;width:100%;font-size:12.5px}table.t th,table.t td{padding:5px 8px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}
table.t th:first-child,table.t td:first-child,table.t td.l,table.t th.l{text-align:left}table.t th{color:var(--mut);font-weight:600;position:sticky;top:0;background:#fff}
.sc{overflow:auto;max-height:430px}
td.h{text-align:center;font-weight:600;min-width:58px}
.pill{display:inline-block;padding:1px 8px;border-radius:99px;font-size:11.5px;font-weight:600;color:#fff}
.pill.red{background:var(--red)}.pill.amb{background:var(--amb);color:#222}.pill.grn{background:var(--grn)}
.chk{display:grid;grid-template-columns:auto 1fr auto;gap:6px 12px;align-items:center;font-size:13px}
.donutwrap{display:flex;gap:14px;align-items:center;flex-wrap:wrap}.donut{width:190px;height:190px;flex:none}
.chips{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:12px}.chips button{border:1px solid var(--line);background:#fff;border-radius:99px;padding:5px 12px;cursor:pointer;font:inherit}
.chips button.on{background:var(--navy);color:#fff;border-color:var(--navy)}
footer{color:var(--mut);font-size:11.5px;margin-top:22px;line-height:1.6}
#conf{position:fixed;right:12px;bottom:8px;font-size:10px;line-height:1.3;text-align:right;color:#666;background:rgba(255,255,255,.85);padding:3px 8px;border-radius:4px;letter-spacing:.03em;z-index:50;pointer-events:none}#conf b{color:#C62828}
main{padding-bottom:60px}
@media print{header .bar{display:none}.tabs{display:none}}
</style></head><body>
<header>
 <h1><svg class="lg-v" role="img" aria-label="Vertiv logo" fill="#FE5B1B" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512" data-selfhst="vertiv"><path d="m512 269.4c0 99.6-57.4 185.8-141.1 227.7L256.1 382.8l228.6-227.6H355.5l-99.4 99-.1-.1-99.4-99H27.3c42-83.3 128.8-140.4 228.8-140.4s186.6 57.2 228.6 140.5l.1-.1c18 35.5 27.2 74.7 27.2 114.3m-512 .3c0 99.5 57.4 185.7 141.1 227.6L256 383 27.3 155.2C9.3 190.7 0 229.9 0 269.7"/></svg><span class="wm">VERTIV</span><span>SIOP Dashboard — Sales, Inventory &amp; Operations Planning</span></h1>
 <div class="sub" id="sub"></div>
 <div class="bar">
  <div class="seg" id="yr"></div>
  <label>Business unit <select id="bu"></select></label>
  <label><input type="checkbox" id="svc" checked> Include Service in shipments &amp; revenue</label>
 </div>
 <div class="tabs" id="tabs"></div>
</header>
<main><div id="view"></div>
<footer id="foot"></footer></main>
<div id="conf"><b>Strictly Confidential</b><br>For Internal Use Only</div>
<script>
const D=/*__DATA__*/null;
const MN=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'],YEARS=[2025,2026,2027];
const BUS=['Thermal Management','Power Management','IT Systems','Infra Solutions','Service'];
const BUC={'Thermal Management':'#FE5B1B','Power Management':'#333333','IT Systems':'#8C8C8C','Infra Solutions':'#FFA76F','Service':'#5C5C5C'};
const YC={2025:'#B3B3B3',2026:'#666666',2027:'#FE5B1B'};
const RED='#C62828',AMB='#f2a900',GRN='#1a9850';
const S={year:2027,bu:'All',svc:true,tab:0};
const $=s=>document.querySelector(s);
const esc=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const fN=(v,d=0)=>(v==null||isNaN(v))?'–':Number(v).toLocaleString('en-IN',{maximumFractionDigits:d,minimumFractionDigits:d});
const cr=v=>v, fCr=v=>fN(v,0), pc=(a,b)=>b?a/b*100:null, fP=(v,d=1)=>v==null?'–':fN(v,d)+'%';
const sum=(rs,k)=>rs.reduce((a,r)=>a+(r[k]||0),0);
const mon=(rs,k)=>{const a=Array(12).fill(0);rs.forEach(r=>a[r.m-1]+=r[k]||0);return a};
const qtr=(rs,k)=>{const a=[0,0,0,0];rs.forEach(r=>a[Math.ceil(r.m/3)-1]+=r[k]||0);return a};
const grp=(rs,f)=>{const m=new Map();rs.forEach(r=>{const k=f(r);if(!m.has(k))m.set(k,[]);m.get(k).push(r)});return m};
const F=(y,o={})=>D.rows.filter(r=>(y==null||r.y===y)&&(o.allbu||S.bu==='All'||r.bu===S.bu)&&(o.prod?r.bu!=='Service':(S.svc||r.bu!=='Service')));
const dtype=y=>{const t=new Set(D.rows.filter(r=>r.y===y).map(r=>r.dt));return [...t].join(' / ')};
function niceMax(v){if(v<=0)return 1;const p=Math.pow(10,Math.floor(Math.log10(v))),n=v/p;return(n<=1?1:n<=2?2:n<=2.5?2.5:n<=5?5:10)*p}
const legend=ss=>'<div class="lg">'+ss.map(s=>`<span><i style="background:${s.c}"></i>${esc(s.n)}</span>`).join('')+'</div>';
const short=(s,n=26)=>s.length>n?s.slice(0,n-1)+'…':s;

/* ---------- SVG charts (no external libraries) ---------- */
function line(o){const W=760,H=o.h||250,m={l:58,r:14,t:10,b:26},iw=W-m.l-m.r,ih=H-m.t-m.b,n=o.labels.length;
 const mx=niceMax(Math.max(1,...o.series.flatMap(s=>s.d))),x=i=>m.l+(n>1?i*iw/(n-1):iw/2),y=v=>m.t+ih-v/mx*ih;
 let s=`<svg viewBox="0 0 ${W} ${H}" class="chart">`;
 for(let i=0;i<=4;i++){const t=mx*i/4;s+=`<line x1="${m.l}" x2="${W-m.r}" y1="${y(t)}" y2="${y(t)}" class="gl"/><text x="${m.l-6}" y="${y(t)+4}" text-anchor="end">${fN(t)}</text>`}
 const st=o.step||Math.ceil(n/12);o.labels.forEach((l,i)=>{if(i%st===0)s+=`<text x="${x(i)}" y="${H-8}" text-anchor="middle">${l}</text>`});
 o.series.forEach(se=>{s+=`<path d="${se.d.map((v,i)=>(i?'L':'M')+x(i).toFixed(1)+' '+y(v).toFixed(1)).join('')}" fill="none" stroke="${se.c}" stroke-width="2.4" ${se.dash?'stroke-dasharray="6 4"':''}/>`;
  if(n<=24)se.d.forEach((v,i)=>{s+=`<circle cx="${x(i)}" cy="${y(v)}" r="3.2" fill="${se.c}"><title>${esc(se.n)} · ${o.labels[i]}: ${fN(v)}</title></circle>`})});
 return s+'</svg>'+legend(o.series)}
function cols(o){const W=760,H=o.h||250,m={l:58,r:14,t:10,b:26},iw=W-m.l-m.r,ih=H-m.t-m.b,n=o.labels.length,k=o.series.length;
 const tops=o.stacked?o.labels.map((_,i)=>o.series.reduce((a,s)=>a+Math.max(0,s.d[i]),0)):o.series.flatMap(s=>s.d);
 const mx=niceMax(Math.max(1,...tops)),y=v=>m.t+ih-v/mx*ih,gw=iw/n,bw=o.stacked?gw*.62:gw*.8/k;
 let s=`<svg viewBox="0 0 ${W} ${H}" class="chart">`;
 for(let i=0;i<=4;i++){const t=mx*i/4;s+=`<line x1="${m.l}" x2="${W-m.r}" y1="${y(t)}" y2="${y(t)}" class="gl"/><text x="${m.l-6}" y="${y(t)+4}" text-anchor="end">${fN(t)}</text>`}
 o.labels.forEach((l,i)=>{const cx=m.l+gw*i+gw/2;s+=`<text x="${cx}" y="${H-8}" text-anchor="middle">${l}</text>`;let acc=0;
  o.series.forEach((se,j)=>{const v=Math.max(0,se.d[i]||0);const bx=o.stacked?cx-bw/2:m.l+gw*i+gw*.1+j*bw;const y0=o.stacked?y(acc+v):y(v),h=o.stacked?y(acc)-y(acc+v):y(0)-y(v);acc+=v;
   s+=`<rect x="${bx.toFixed(1)}" y="${y0.toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(0,h).toFixed(1)}" fill="${se.c}" rx="1.5"><title>${esc(se.n)} · ${l}: ${fN(se.d[i])}</title></rect>`})});
 return s+'</svg>'+legend(o.series)}
function hbar(o){const lw=o.lw||190,rh=24,W=760,H=o.items.length*rh+6,mx=Math.max(1e-9,...o.items.map(i=>i.v)),bw=W-lw-90;
 let s=`<svg viewBox="0 0 ${W} ${H}" class="chart">`;
 o.items.forEach((it,i)=>{const w=Math.max(1,it.v/mx*bw),yy=i*rh+3;s+=`<text x="${lw-8}" y="${yy+15}" text-anchor="end">${esc(short(it.l,30))}</text><rect x="${lw}" y="${yy+2}" width="${w}" height="${rh-8}" fill="${it.c||o.c||'#FE5B1B'}" rx="2"><title>${esc(it.l)}: ${fN(it.v)}</title></rect><text x="${lw+w+6}" y="${yy+15}">${it.t||fN(it.v)}</text>`});
 return s+'</svg>'}
function hbar2(o){const lw=190,rh=34,W=760,H=o.items.length*rh+6,mx=Math.max(1e-9,...o.items.flatMap(i=>[i.a,i.b])),bw=W-lw-90;
 let s=`<svg viewBox="0 0 ${W} ${H}" class="chart">`;
 o.items.forEach((it,i)=>{const yy=i*rh+3;s+=`<text x="${lw-8}" y="${yy+18}" text-anchor="end">${esc(short(it.l,30))}</text>`;
  [[it.a,o.c[0]],[it.b,o.c[1]]].forEach(([v,c],j)=>{const w=Math.max(1,v/mx*bw);s+=`<rect x="${lw}" y="${yy+j*13}" width="${w}" height="11" fill="${c}" rx="2"><title>${esc(it.l)} ${o.n[j]}: ${fN(v)}</title></rect><text x="${lw+w+5}" y="${yy+j*13+10}" style="font-size:10px">${fN(v)}</text>`})});
 return s+'</svg>'+legend(o.n.map((n,i)=>({n,c:o.c[i]})))}
function donut(items,center,cs){const tot=items.reduce((a,i)=>a+Math.max(0,i.v),0)||1;let a0=-Math.PI/2;const R=82,r=52,cx=95,cy=95;let s='<svg viewBox="0 0 190 190" class="donut">';
 items.filter(i=>i.v>0).forEach(it=>{const f=it.v/tot,a1=a0+f*2*Math.PI;if(f>.9999)s+=`<circle cx="${cx}" cy="${cy}" r="67" fill="none" stroke="${it.c}" stroke-width="30"><title>${esc(it.l)}</title></circle>`;
  else{const L=f>.5?1:0,p=(a,q)=>[cx+q*Math.cos(a),cy+q*Math.sin(a)];const A=p(a0,R),B=p(a1,R),C=p(a1,r),E=p(a0,r);
   s+=`<path d="M${A} A${R} ${R} 0 ${L} 1 ${B} L${C} A${r} ${r} 0 ${L} 0 ${E}Z" fill="${it.c}"><title>${esc(it.l)}: ${fN(it.v)} L (${fN(f*100,1)}%)</title></path>`}a0=a1});
 s+=`<text x="95" y="93" text-anchor="middle" style="font-size:17px;font-weight:700;fill:#1c2433">${center}</text><text x="95" y="109" text-anchor="middle" style="font-size:10px">${cs||''}</text></svg>`;
 return `<div class="donutwrap">${s}<div class="lg" style="flex-direction:column;gap:5px">${items.map(i=>`<span><i style="background:${i.c}"></i>${esc(i.l)}: <b>${fN(i.v)} L</b> (${fN(Math.max(0,i.v)/tot*100,1)}%)</span>`).join('')}</div></div>`}
function covColor(c){if(c==null)return'#f1f5f9';return c>=100?'#b7e4c7':c>=95?'#d8f0c2':c>=85?'#fde9a8':c>=70?'#fbc48a':'#f4938b'}
const kpi=(l,v,s,t='')=>`<div class="kpi ${t}"><div class="l">${l}</div><div class="v">${v}</div><div class="s">${s||''}</div></div>`;
const card=(t,d,b,c='')=>`<div class="card ${c}"><h3>${t}</h3><div class="d">${d||''}</div>${b}</div>`;
const read=ls=>`<div class="read"><b class="t">Key Indicators</b><ul>${ls.map(l=>`<li>${l}</li>`).join('')}</ul></div>`;
const pill=(t,c)=>`<span class="pill ${c}">${t}</span>`;
const scope=()=>S.bu==='All'?'All business units':S.bu;

/* ---------- shared analytics ---------- */
function prodGap(P){return [...grp(P,r=>r.p)].map(([p,rs])=>({p,bu:rs[0].bu,dv:sum(rs,'dv'),sv:sum(rs,'sv'),hv:sum(rs,'hv'),rev:sum(rs,'rev'),gap:sum(rs,'sv')-sum(rs,'dv'),
  worst:(()=>{const d=mon(rs,'dv'),s=mon(rs,'sv');let w=-1,g=0;d.forEach((x,i)=>{if(s[i]-x<g){g=s[i]-x;w=i}});return w<0?'–':MN[w]})()}))}
function plan(y){ // is the plan achievable?
 const A=F(y,{allbu:true}),P=F(y,{prod:true,allbu:true}),pr=F(y-1,{allbu:true}),prP=F(y-1,{prod:true,allbu:true});
 const dem=sum(P,'dv'),sup=sum(P,'sv'),rev=sum(A,'rev'),revP=sum(P,'rev'),prRev=sum(pr,'rev');
 const cov=pc(sup,dem),md=mon(P,'dv'),ms=mon(P,'sv'),lowM=md.map((d,i)=>pc(ms[i],d)).map((c,i)=>c!=null&&c<85?MN[i]:null).filter(Boolean);
 const mr=mon(A,'rev'),h2=pc(mr.slice(6).reduce((a,b)=>a+b,0),rev),peak=Math.max(...mr)/(rev/12||1);
 const pg=prodGap(P).filter(x=>x.gap<0).sort((a,b)=>a.gap-b.gap),totSh=pg.reduce((a,x)=>a+x.gap,0),top3=pc(pg.slice(0,3).reduce((a,x)=>a+x.gap,0),totSh);
 const gr=prRev>0?(rev/prRev-1)*100:null,cv=pc(revP,sup);
 const items=[
  ['Supply coverage of demand (products)',fP(cov),cov>=95?'grn':cov>=85?'amb':'red','Supply ÷ demand over the year'],
  ['Months with coverage below 85%',lowM.length?lowM.join(', '):'None',lowM.length>=4?'red':lowM.length?'amb':'grn',lowM.length+' of 12 months'],
  ['Revenue as % of planned supply (products)',fP(cv),cv==null?'amb':cv>100?'red':cv>95?'amb':'grn','Above ~95% leaves little room for slippage'],
  ['Revenue growth vs prior year',gr==null?'n/a':fP(gr),gr==null?'amb':gr>40?'red':gr>20?'amb':'grn','Total revenue incl. Service'],
  ['H2 share of annual revenue',fP(h2),h2>58?'red':h2>53?'amb':'grn','Back-loading raises execution risk'],
  ['Peak month ÷ average month',fN(peak,2)+'×',peak>1.5?'red':peak>1.25?'amb':'grn','Capacity ramp required'],
  ['Top-3 products share of total shortage',fP(top3),top3>60?'red':top3>40?'amb':'grn','Concentrated gaps are fixable, but need focus']];
 const reds=items.filter(i=>i[2]==='red').length,ambs=items.filter(i=>i[2]==='amb').length;
 return {items,reds,ambs,cov,gr,h2,pg,top3,lowM,rev,sup,dem,cv,verdict:reds>=3?['red','HIGH RISK – plan is not supported by current supply']:reds>=1||ambs>=3?['amb','ACHIEVABLE ONLY WITH ACTIONS – gaps must be closed']:['grn','ACHIEVABLE – supply broadly covers the plan']}}

/* ---------- Dashboard 1 ---------- */
function d1(){const y=S.year,A=F(y),P=F(y,{prod:true});
 const dem=sum(P,'dv'),sup=sum(P,'sv'),shp=sum(A,'hv'),rev=sum(A,'rev'),tr=sum(A,'tr'),ic=sum(A,'ic'),gap=sup-dem,ful=pc(sup,dem),pl=plan(y);
 const bu=[...grp(F(y,{allbu:true}),r=>r.bu)].map(([b,rs])=>({l:b,v:cr(sum(rs,'rev')),c:BUC[b]})).sort((a,b)=>b.v-a.v);
 const un=Math.max(0,rev-tr-ic);const dn=[{l:'Trade',v:tr,c:'#FE5B1B'},{l:'Intercompany',v:ic,c:'#333333'}];if(un>rev*.005)dn.push({l:'Not classified (Service / n.a.)',v:un,c:'#cbd5e1'});
 const qs=YEARS.map(Y=>({n:'CY'+String(Y).slice(2),c:YC[Y],d:qtr(F(Y),'rev').map(cr)}));
 const gp=pl.pg[0];
 const msg=[`<b>${pl.verdict[1]}</b> for CY${String(y).slice(2)}.`,
  `Supply covers <b>${fP(pl.cov)}</b> of product demand — a shortfall of <b>₹${fCr(Math.abs(Math.min(0,sup-dem)))} L</b> (value basis).`,
  gp?`Largest single shortage: <b>${esc(gp.p)}</b> (₹${fCr(-gp.gap)} L, ${fP(pc(gp.sv,gp.dv),0)} coverage). Top 3 products explain ${fP(pl.top3,0)} of the total shortage.`:'No product-level shortages.',
  pl.gr!=null?`Revenue plan is <b>${fP(pl.gr,0)}</b> above the prior year and ${fP(pl.h2,0)} of it falls in H2.`:'No prior-year revenue available for growth comparison.'];
 return `${read(msg)}
 <div class="kpis">${kpi('Total Demand',fCr(dem)+' L','Products, '+scope())}${kpi('Total Supply',fCr(sup)+' L','Planned availability')}
 ${kpi('Total Shipments',fCr(shp)+' L','Planned dispatch value')}${kpi('Total Revenue',fCr(rev)+' L',dtype(y)+' basis')}
 ${kpi('Supply Gap',(gap<0?'−':'+')+fCr(Math.abs(gap))+' L',gap<0?'Shortage':'Surplus',gap<0?'red':'grn')}
 ${kpi('Demand Fulfilment',fP(ful),'Supply ÷ Demand',ful>=95?'grn':ful>=85?'amb':'red')}
 ${kpi('Trade Revenue',fCr(tr)+' L',fP(pc(tr,rev))+' of revenue')}${kpi('Intercompany Revenue',fCr(ic)+' L',fP(pc(ic,rev))+' of revenue')}</div>
 <div class="grid g2">
 ${card('Monthly demand vs supply vs shipments','INR Lakhs · demand &amp; supply = physical products; shipments '+(S.svc?'incl.':'excl.')+' Service',line({labels:MN,series:[{n:'Demand',c:'#333333',d:mon(P,'dv').map(cr)},{n:'Supply',c:'#FE5B1B',d:mon(P,'sv').map(cr)},{n:'Shipments',c:'#8C8C8C',d:mon(A,'hv').map(cr)}]}))}
 ${card('Revenue by business unit','INR Lakhs, CY'+y,hbar({items:bu.map(b=>({...b,t:fN(b.v)})),lw:150}))}
 ${card('Monthly revenue trend','INR Lakhs',cols({labels:MN,series:[{n:'Revenue',c:'#FE5B1B',d:mon(A,'rev').map(cr)}]}))}
 ${card('Trade vs intercompany revenue','Share of CY'+y+' revenue',(tr+ic>0)?donut(dn,fN(rev)+' L','Total revenue'):'<p class="d">Trade / Interco split is not available in the CY25 sheets.</p>')}
 ${card('Quarterly revenue, CY25 – CY27','INR Lakhs, clustered by year',cols({labels:['Q1','Q2','Q3','Q4'],series:qs}))}
 ${card('Is the CY'+String(y).slice(2)+' plan achievable?',pill(pl.verdict[1],pl.verdict[0]),`<div class="chk">${pl.items.map(i=>`<span>${i[0]}<br><small style="color:#64748b">${i[3]}</small></span><b>${i[1]}</b>${pill(i[2]==='grn'?'OK':i[2]==='amb'?'WATCH':'RISK',i[2])}`).join('')}</div>`)}
 </div>`}

/* ---------- Dashboard 2 ---------- */
function d2(){const y=S.year,P=F(y,{prod:true});if(!P.length)return '<div class="hint">Service has no supply plan in the workbook (demand = supply), so there is no supply-gap analysis for this selection. Choose another business unit.</div>';
 const dem=sum(P,'dv'),sup=sum(P,'sv'),pg=prodGap(P),short=pg.filter(x=>x.gap<0).sort((a,b)=>a.gap-b.gap),tot=short.reduce((a,x)=>a+x.gap,0);
 const md=mon(P,'dv'),ms=mon(P,'sv'),cvm=md.map((d,i)=>pc(ms[i],d)),wi=cvm.reduce((w,c,i)=>c!=null&&c<(cvm[w]??999)?i:w,0);
 const crit=pg.filter(x=>x.dv>0&&pc(x.sv,x.dv)<85).length;
 const msg=[`Net supply coverage is <b>${fP(pc(sup,dem))}</b>; gross product shortages total <b>₹${fCr(-tot)} L</b> across ${short.length} products.`,
  short[0]?`Immediate supply coordination: <b>${short.slice(0,3).map(x=>esc(x.p)).join(', ')}</b> (${fP(pc(short.slice(0,3).reduce((a,x)=>a+x.gap,0),tot),0)} of the shortage).`:'',
  `Weakest month is <b>${MN[wi]}</b> at ${fP(cvm[wi])} coverage. ${crit} product lines are below 85% coverage.`,
  'Net coverage hides surpluses on some lines (e.g. where supply &gt; demand) – these cannot offset shortages on others.'].filter(Boolean);
 const yrs=[];YEARS.forEach(Y=>{const p=F(Y,{prod:true});MN.forEach((m,i)=>yrs.push({l:m+" "+String(Y).slice(2),d:mon(p,'dv')[i],s:mon(p,'sv')[i]}))});
 const bus=BUS.filter(b=>b!=='Service'&&P.some(r=>r.bu===b));
 const hm=pg.filter(x=>x.dv>0||x.sv>0).sort((a,b)=>a.gap-b.gap);
 const hmRows=hm.map(x=>{const rs=P.filter(r=>r.p===x.p),d=mon(rs,'dv'),s=mon(rs,'sv');return `<tr><td class="l">${esc(x.p)}</td>${d.map((v,i)=>{const c=pc(s[i],v),g=(s[i]-v);return `<td class="h" style="background:${covColor(c)}" title="${esc(x.p)} ${MN[i]}: demand ${fN(v)} · supply ${fN(s[i])} · coverage ${fP(c,0)}">${v>0||s[i]>0?fN(g):''}</td>`}).join('')}</tr>`}).join('');
 return `${read(msg)}
 <div class="kpis">${kpi('Total Demand',fCr(dem)+' L',scope())}${kpi('Total Supply',fCr(sup)+' L','')}${kpi('Supply Coverage %',fP(pc(sup,dem)),'Supply ÷ Demand × 100',pc(sup,dem)>=95?'grn':pc(sup,dem)>=85?'amb':'red')}
 ${kpi('Gross Shortage',fCr(-tot)+' L',short.length+' products short','red')}${kpi('Lines below 85% coverage',crit,'need supply coordination',crit?'red':'grn')}${kpi('Weakest month',MN[wi],fP(cvm[wi])+' coverage','amb')}</div>
 <div class="grid g2">
 ${card('Monthly demand vs supply','INR Lakhs, clustered',cols({labels:MN,series:[{n:'Demand',c:'#333333',d:md.map(cr)},{n:'Supply',c:'#FE5B1B',d:ms.map(cr)}]}))}
 ${card('Product-wise shortages (top 12)','Demand − supply where supply is short, INR Lakhs',hbar({items:short.slice(0,12).map(x=>({l:x.p,v:-x.gap,c:RED,t:fN(-x.gap)+' · '+fP(pc(x.sv,x.dv),0)})),lw:190}))}
 ${card('Demand trend CY25 – CY27','Monthly, INR Lakhs (physical products)',line({labels:yrs.map(a=>a.l),step:3,h:250,series:[{n:'Demand',c:'#333333',d:yrs.map(a=>a.d)},{n:'Supply',c:'#FE5B1B',dash:1,d:yrs.map(a=>a.s)}]}))}
 ${card('Business unit × month – supply coverage %','Colour = coverage; hover for gap',`<div class="sc"><table class="t"><tr><th>Business unit</th>${MN.map(m=>`<th>${m}</th>`).join('')}<th>CY</th></tr>${bus.map(b=>{const rs=P.filter(r=>r.bu===b),d=mon(rs,'dv'),s=mon(rs,'sv');return `<tr><td class="l">${b}</td>${d.map((v,i)=>{const c=pc(s[i],v);return `<td class="h" style="background:${covColor(c)}" title="Gap ${fN((s[i]-v))} L">${c==null?'':fN(c,0)+'%'}</td>`}).join('')}<td class="h" style="background:${covColor(pc(sum(rs,'sv'),sum(rs,'dv')))}">${fN(pc(sum(rs,'sv'),sum(rs,'dv')),0)}%</td></tr>`}).join('')}</table></div>
 <div class="lg"><span><i style="background:#f4938b"></i>&lt;70%</span><span><i style="background:#fbc48a"></i>70–85%</span><span><i style="background:#fde9a8"></i>85–95%</span><span><i style="background:#d8f0c2"></i>95–100%</span><span><i style="background:#b7e4c7"></i>≥100%</span></div>`)}
 </div>
 <div class="card" style="margin-top:14px"><h3>Heatmap – monthly supply gap by product (INR Lakhs, supply − demand)</h3><div class="d">Negative = shortage. Colour shows coverage %. Sorted worst first.</div><div class="sc" style="max-height:520px"><table class="t"><tr><th>Product</th>${MN.map(m=>`<th>${m}</th>`).join('')}</tr>${hmRows}</table></div></div>
 <div class="card" style="margin-top:14px"><h3>Products requiring immediate supply coordination</h3><div class="d">Coverage below 85% – ranked by size of gap</div><div class="sc"><table class="t"><tr><th class="l">Product</th><th class="l">Business unit</th><th>Demand L</th><th>Supply L</th><th>Gap L</th><th>Coverage</th><th>Worst month</th><th class="l">Suggested action</th></tr>
 ${pg.filter(x=>x.dv>0&&pc(x.sv,x.dv)<85).sort((a,b)=>a.gap-b.gap).map(x=>{const c=pc(x.sv,x.dv);return `<tr><td class="l">${esc(x.p)}</td><td class="l">${x.bu}</td><td>${fCr(x.dv)}</td><td>${fCr(x.sv)}</td><td style="color:${RED}">${fN(x.gap)}</td><td>${pill(fP(c,0),c<70?'red':'amb')}</td><td>${x.worst}</td><td class="l">${c<70?'Escalate: expedite / alternate source':'Coordinate supply with factory & procurement'}</td></tr>`}).join('')||'<tr><td colspan="8" class="l">No product below 85% coverage.</td></tr>'}</table></div></div>`}

/* ---------- Dashboard 3 ---------- */
function d3(){const y=S.year,A=F(y),P=F(y,{prod:true}),pa=F(y-1);
 const shp=sum(A,'hv'),pshp=sum(pa,'hv'),sP=sum(P,'hv'),dP=sum(P,'dv'),ms=mon(A,'hv'),gr=pshp>0?(shp/pshp-1)*100:null,pk=ms.indexOf(Math.max(...ms));
 const bu=[...grp(F(y,{allbu:true}),r=>r.bu)].map(([b,rs])=>({l:b,v:sum(rs,'hv')})).sort((a,b)=>b.v-a.v),bt=bu.reduce((a,b)=>a+b.v,0);
 const pr=[...grp(A,r=>r.p)].map(([p,rs])=>({l:p,v:sum(rs,'hv'),bu:rs[0].bu})).sort((a,b)=>b.v-a.v);
 const top=pr.slice(0,8),oth=pr.slice(8).reduce((a,b)=>a+b.v,0),pal=['#FE5B1B','#333333','#8C8C8C','#FFA76F','#5C5C5C','#FF8A50','#A6A6A6','#D9D9D9','#cbd5e1'];
 const dn=top.map((t,i)=>({l:t.l,v:t.v,c:pal[i]}));if(oth>0)dn.push({l:'Others',v:oth,c:pal[8]});
 const comp=[];[y-1,y].forEach(Y=>{if(Y>=2025)comp.push({n:'CY'+String(Y).slice(2),c:YC[Y],d:mon(F(Y),'hv').map(cr)})});
 const qs=YEARS.map(Y=>({n:'CY'+String(Y).slice(2),c:YC[Y],d:qtr(F(Y),'hv').map(cr)}));
 const msg=[`CY${String(y).slice(2)} planned shipments: <b>₹${fCr(shp)} L</b>${gr!=null?` (${gr>=0?'+':''}${fN(gr,0)}% vs CY${String(y-1).slice(2)})`:''}; peak month <b>${MN[pk]}</b> at ₹${fCr(ms[pk])} L vs average ₹${fCr(shp/12)} L.`,
  `Shipments equal <b>${fP(pc(sP,dP))}</b> of product demand — the remainder is un-dispatched demand.`,
  `Top 3 products carry <b>${fP(pc(pr.slice(0,3).reduce((a,b)=>a+b.v,0),shp),0)}</b> of shipments (${pr.slice(0,3).map(x=>esc(x.l)).join(', ')}); dispatch teams should plan capacity around them.`,
  `H2 holds <b>${fP(pc(ms.slice(6).reduce((a,b)=>a+b,0),shp),0)}</b> of the year’s shipments – logistics must be ready for the ramp from ${MN[ms.findIndex((v,i)=>i>2&&v>ms[0]*1.5)]||'mid-year'}.`];
 return `${read(msg)}
 <div class="kpis">${kpi('Total Planned Shipments',fCr(shp)+' L',scope()+' · INR value')}${kpi('Avg Monthly Shipments',fCr(shp/12)+' L','12-month average')}
 ${kpi('Shipment-to-Demand Ratio',fP(pc(sP,dP)),'Products: shipments ÷ demand',pc(sP,dP)>=95?'grn':pc(sP,dP)>=85?'amb':'red')}
 ${kpi('Shipment Growth %',gr==null?'n/a':(gr>=0?'+':'')+fN(gr,1)+'%','vs CY'+String(y-1).slice(2))}${kpi('Peak month',MN[pk],fCr(ms[pk])+' L')}</div>
 <div class="grid g2">
 ${card('Monthly shipment trend','INR Lakhs',line({labels:MN,series:[{n:'Shipments',c:'#8C8C8C',d:ms.map(cr)},{n:'Demand (products)',c:'#333333',dash:1,d:mon(P,'dv').map(cr)}]}))}
 ${card('Business unit shipment contribution','Share of shipments',hbar({items:bu.map(b=>({l:b.l,v:b.v,c:BUC[b.l],t:fN(b.v)+' · '+fP(pc(b.v,bt),0)})),lw:150}))}
 ${card('CY'+String(y-1).slice(2)+' vs CY'+String(y).slice(2)+' shipments','Monthly, INR Lakhs',cols({labels:MN,series:comp}))}
 ${card('Quarterly shipment comparison','INR Lakhs',cols({labels:['Q1','Q2','Q3','Q4'],series:qs}))}
 ${card('Product-wise shipment distribution','Top 8 products + others',donut(dn,fN(shp)+' L','Shipments'))}
 ${card('Top 10 products by shipment','INR Lakhs',hbar({items:pr.slice(0,10).map(p=>({l:p.l,v:p.v,c:BUC[p.bu]})),lw:190}))}
 </div>`}

/* ---------- Dashboard 4 ---------- */
function d4(){const y=S.year,A=F(y),rev=sum(A,'rev'),tr=sum(A,'tr'),ic=sum(A,'ic'),mr=mon(A,'rev'),qr=qtr(A,'rev'),pk=mr.indexOf(Math.max(...mr)),pl=plan(y);
 const bu=[...grp(F(y,{allbu:true}),r=>r.bu)].map(([b,rs])=>({l:b,v:sum(rs,'rev'),c:BUC[b]})).sort((a,b)=>b.v-a.v);
 const pm=[...grp(A,r=>r.p)].map(([p,rs])=>({p,bu:rs[0].bu,q:qtr(rs,'rev'),t:sum(rs,'rev'),tr:sum(rs,'tr'),ic:sum(rs,'ic')})).sort((a,b)=>b.t-a.t);
 const hasSplit=tr+ic>0,svcRev=sum(A.filter(r=>r.bu==='Service'),'rev');
 const msg=[`${y===2027?'CY27 plan':'CY'+y} revenue is <b>₹${fCr(rev)} L</b> (${dtype(y)}); ${fP(pc(qr[0]+qr[1],rev),0)} lands in H1 and ${fP(pc(qr[2]+qr[3],rev),0)} in H2. Peak month is <b>${MN[pk]}</b> (₹${fCr(mr[pk])} L).`,
  `Top contributors: ${bu.slice(0,2).map(b=>`<b>${b.l}</b> (${fP(pc(b.v,rev),0)})`).join(' and ')}; top product line is <b>${esc(pm[0].p)}</b> (${fP(pc(pm[0].t,rev),0)}).`,
  hasSplit?`Intercompany revenue is <b>${fP(pc(ic,rev),0)}</b> of the plan — external (trade) demand must deliver ₹${fCr(tr)} L.`:'Trade vs intercompany split is not available for this year.',
  `Achievability: ${pl.verdict[1]}. Revenue equals ${fP(pl.cv,0)} of planned product supply.`];
 return `${read(msg)}
 <div class="kpis">${kpi('Total Planned Revenue',fCr(rev)+' L',dtype(y))}${kpi('Trade Revenue',hasSplit?fCr(tr)+' L':'n/a',fP(pc(tr,rev))+' of total')}${kpi('Intercompany Revenue',hasSplit?fCr(ic)+' L':'n/a',fP(pc(ic,rev))+' of total')}
 ${kpi('H1 / H2',fN(pc(qr[0]+qr[1],rev),0)+'% / '+fN(pc(qr[2]+qr[3],rev),0)+'%','₹'+fCr(qr[0]+qr[1])+' / '+fCr(qr[2]+qr[3])+' L')}${kpi('Peak month',MN[pk],fCr(mr[pk])+' L')}${kpi('Service revenue',fCr(svcRev)+' L',fP(pc(svcRev,rev))+' of total')}</div>
 <div class="grid g2">
 ${card('Monthly revenue','INR Lakhs',line({labels:MN,series:[{n:'Revenue',c:'#FE5B1B',d:mr.map(cr)},{n:'Prior year',c:'#94a3b8',dash:1,d:mon(F(y-1),'rev').map(cr)}].filter(s=>s.d.some(v=>v>0))}))}
 ${card('Revenue by business unit','INR Lakhs',hbar({items:bu.map(b=>({...b,t:fN(b.v)+' · '+fP(pc(b.v,rev),0)})),lw:150}))}
 ${card('Quarterly revenue','Q1–Q4, INR Lakhs',cols({labels:['Q1','Q2','Q3','Q4'],series:[{n:'Revenue',c:'#FE5B1B',d:qr.map(cr)}]}))}
 ${card('Trade vs intercompany (stacked)','Monthly, INR Lakhs. Trade can be negative on lines where interco offsets it.',hasSplit?cols({labels:MN,stacked:1,series:[{n:'Trade',c:'#FE5B1B',d:mon(A,'tr').map(cr)},{n:'Intercompany',c:'#333333',d:mon(A,'ic').map(cr)}]}):'<p class="d">Not available for CY25.</p>')}
 </div>
 <div class="card" style="margin-top:14px"><h3>Product revenue matrix</h3><div class="d">INR Lakhs · L2 product lines only (sub-products excluded to avoid double counting)</div><div class="sc" style="max-height:520px"><table class="t"><tr><th class="l">Product</th><th class="l">Business unit</th><th>Q1</th><th>Q2</th><th>Q3</th><th>Q4</th><th>Total</th><th>Share</th><th>Trade</th><th>Interco</th></tr>
 ${pm.map(x=>`<tr><td class="l">${esc(x.p)}</td><td class="l">${x.bu}</td>${x.q.map(v=>`<td>${fN(v)}</td>`).join('')}<td><b>${fN(x.t)}</b></td><td>${fP(pc(x.t,rev),1)}</td><td>${hasSplit&&x.bu!=='Service'?fN(x.tr):'–'}</td><td>${hasSplit&&x.bu!=='Service'?fN(x.ic):'–'}</td></tr>`).join('')}
 <tr><td class="l"><b>Total</b></td><td></td>${qr.map(v=>`<td><b>${fN(v)}</b></td>`).join('')}<td><b>${fN(rev)}</b></td><td>100%</td><td><b>${fN(tr)}</b></td><td><b>${fN(ic)}</b></td></tr></table></div></div>`}

/* ---------- Dashboard 5 ---------- */
const FOCUS=['Direct Expansion','Chilled Water','HD+Liquid Cooling','Edge Thermal','Large Power Converters','Medium UPS','Energy Storage (Battery)','Large Power Distribution'];
function d5(){const y=S.year,A=F(y),P=F(y,{prod:true}),all=F(y,{allbu:true});
 const bu=[...grp(all,r=>r.bu)].map(([b,rs])=>({b,rev:sum(rs,'rev'),dv:b==='Service'?null:sum(rs,'dv'),sv:b==='Service'?null:sum(rs,'sv'),hv:sum(rs,'hv'),tr:sum(rs,'tr'),ic:sum(rs,'ic')})).sort((a,b)=>b.rev-a.rev),tot=sum(all,'rev');
 const pg=prodGap(P).filter(x=>x.dv>0||x.sv>0),pr=[...grp(A,r=>r.p)].map(([p,rs])=>({p,bu:rs[0].bu,rev:sum(rs,'rev'),hv:sum(rs,'hv'),ms:mon(rs,'hv')})).sort((a,b)=>b.rev-a.rev);
 const pal=['#FE5B1B','#333333','#8C8C8C','#FFA76F','#5C5C5C'],t5=pr.slice().sort((a,b)=>b.hv-a.hv).slice(0,5);
 const gaps=pg.filter(x=>x.gap<0).sort((a,b)=>a.gap-b.gap).slice(0,10),dvs=pg.slice().sort((a,b)=>b.dv-a.dv).slice(0,10);
 const fp=prodGap(F(y,{prod:true,allbu:true})).filter(x=>FOCUS.includes(x.p)).sort((a,b)=>FOCUS.indexOf(a.p)-FOCUS.indexOf(b.p)),rv=Object.fromEntries(pr.map(p=>[p.p,p.rev]));
 const b0=bu[0],msg=[`<b>${b0.b}</b> is the largest contributor at ${fP(pc(b0.rev,tot),0)} of CY${String(y).slice(2)} revenue.`,
  gaps[0]?`Largest supply gaps: ${gaps.slice(0,3).map(x=>`<b>${esc(x.p)}</b> (₹${fCr(-x.gap)} L)`).join(', ')}.`:'',
  `Top revenue product line: <b>${esc(pr[0].p)}</b> (₹${fCr(pr[0].rev)} L, ${fP(pc(pr[0].rev,sum(A,'rev')),0)} of ${scope()}).`].filter(Boolean);
 return `${read(msg)}
 <div class="chips">${['All',...BUS].map(b=>`<button class="${S.bu===b?'on':''}" onclick="setBU('${b}')">${b}</button>`).join('')}</div>
 <div class="grid g2">
 ${card('Revenue contribution by business unit','CY'+y+' · INR Lakhs',donut(bu.map(b=>({l:b.b,v:b.rev,c:BUC[b.b]})),fN(tot)+' L','Total revenue'))}
 ${card('Business unit scorecard','INR Lakhs',`<div class="sc"><table class="t"><tr><th class="l">Business unit</th><th>Demand</th><th>Supply</th><th>Coverage</th><th>Shipments</th><th>Revenue</th><th>Share</th></tr>${bu.map(b=>`<tr><td class="l">${b.b}</td><td>${b.dv==null?'–':fCr(b.dv)}</td><td>${b.sv==null?'–':fCr(b.sv)}</td><td>${b.dv==null?'–':pill(fP(pc(b.sv,b.dv),0),pc(b.sv,b.dv)>=95?'grn':pc(b.sv,b.dv)>=85?'amb':'red')}</td><td>${fCr(b.hv)}</td><td><b>${fCr(b.rev)}</b></td><td>${fP(pc(b.rev,tot),0)}</td></tr>`).join('')}</table></div>`)}
 ${card('Product-wise demand vs supply','Top 10 by demand, INR Lakhs',hbar2({items:dvs.map(x=>({l:x.p,a:x.dv,b:x.sv})),n:['Demand','Supply'],c:['#333333','#FE5B1B']}))}
 ${card('Products with the largest supply gaps','Shortfall, INR Lakhs · label shows coverage',hbar({items:gaps.map(x=>({l:x.p,v:-x.gap,c:RED,t:fN(-x.gap)+' · '+fP(pc(x.sv,x.dv),0)})),lw:190}))}
 ${card('Product-wise shipment trend','Top 5 products by shipment, INR Lakhs / month',line({labels:MN,series:t5.map((p,i)=>({n:p.p,c:pal[i],d:p.ms.map(cr)}))}))}
 ${card('Top 10 revenue-generating products','INR Lakhs',hbar({items:pr.slice(0,10).map(p=>({l:p.p,v:p.rev,c:BUC[p.bu]})),lw:190}))}
 </div>
 <div class="card" style="margin-top:14px"><h3>Focus product lines – Thermal &amp; Power Management</h3><div class="d">Direct Expansion, Chilled Water, HD + Liquid Cooling, Edge Thermal · Large Power Converters, Medium UPS, Energy Storage, Power Distribution (Large Power Distribution)</div><div class="sc"><table class="t"><tr><th class="l">Product line</th><th class="l">Business unit</th><th>Demand</th><th>Supply</th><th>Gap</th><th>Coverage</th><th>Revenue</th></tr>
 ${fp.map(x=>`<tr><td class="l">${esc(x.p)}</td><td class="l">${x.bu}</td><td>${fCr(x.dv)}</td><td>${fCr(x.sv)}</td><td style="color:${x.gap<0?RED:GRN}">${fN(x.gap)}</td><td>${pill(fP(pc(x.sv,x.dv),0),pc(x.sv,x.dv)>=95?'grn':pc(x.sv,x.dv)>=85?'amb':'red')}</td><td>${fCr(rv[x.p]||0)}</td></tr>`).join('')}</table></div></div>`}

/* ---------- shell ---------- */
const TABS=[['1 · Executive SIOP',d1],['2 · Demand & Supply',d2],['3 · Shipment Planning',d3],['4 · Revenue Planning',d4],['5 · Product & BU',d5]];
function setBU(b){S.bu=b;$('#bu').value=b;render()}
function render(){
 $('#tabs').innerHTML=TABS.map((t,i)=>`<button class="${i===S.tab?'on':''}" onclick="S.tab=${i};render()">${t[0]}</button>`).join('');
 $('#yr').innerHTML=YEARS.map(y=>`<button class="${y===S.year?'on':''}" onclick="S.year=${y};render()">CY${String(y).slice(2)}</button>`).join('');
 const hasData=F(S.year).length>0;
 $('#view').innerHTML=`<div class="hint"><b>CY${S.year} · ${dtype(S.year)} data</b> · ${scope()} · All currency values are in INR Lakhs (L), as stored in the workbook. Demand, supply and shipments are shown on a <b>value</b> basis because the CY27 quantity blocks in the workbook are essentially empty. Parent product lines only – sub-products are excluded to avoid double counting.</div>`+(hasData?TABS[S.tab][1]():'<div class="hint">No data for this selection.</div>');
}
(function(){$('#sub').textContent='Source: CY 27 EPH SIOP workbook · generated '+D.generated;
 $('#bu').innerHTML=['All',...BUS].map(b=>`<option>${b}</option>`).join('');$('#bu').onchange=e=>{S.bu=e.target.value;render()};
 $('#svc').onchange=e=>{S.svc=e.target.checked;render()};
 $('#foot').innerHTML=`<b>Method notes.</b> (1) Totals use L2 product rows only; workbook sub-totals and L3 sub-products are excluded (no double counting). (2) Quantity and value are never added; this dashboard uses value (INR Lakhs). (3) Data Type comes from each monthly sheet’s header (Actuals / Plan) – CY25 has ${D.rows.filter(r=>r.y===2025&&r.dt==='Actual').length?'3 actual months, the rest plan':'plan data'}; CY26 and CY27 are plan. (4) Demand, supply and gap exclude Service, whose supply equals demand in the workbook. (5) Supply coverage % = Supply ÷ Demand × 100. (6) CY25 sheets have no Service rows and no Trade / Interco split, so CY25 totals are not like-for-like with CY26/27.`;
 render()})();
</script></body></html>
"""

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("workbook", nargs="?", default=None)
    ap.add_argument("--out", default="output")
    args, _ = ap.parse_known_args()
    src = args.workbook
    if not src:
        cands = [f for f in os.listdir(".") if f.lower().endswith(".xlsx") and "SIOP" in f and "master" not in f.lower()]
        src = cands[0] if cands else None
    if not src:
        sys.exit("Usage: python siop_dashboard.py <workbook.xlsx> [--out folder]")
    main(src, args.out)
