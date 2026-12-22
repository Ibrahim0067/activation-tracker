"""
Step 2 - The Activation Tracker.

Run:   python tracker.py                 (report as of 15 Mar 2027)
       python tracker.py --as-of 2027-02-28

What it does, in order:
  1. READ     the three data files (clients, activations, orders)
  2. CHECK    every activation: completed, overdue, due this week, upcoming or cancelled
  3. MEASURE  revenue per activation (and return on its budget), per week, per client
  4. FLAG     client accounts that are growing, declining, untapped or never activated
  5. WRITE    an Excel report, a browser dashboard and a ready-to-send summary email

Everything lands in the output/ folder. Re-run it any week and the whole report
rebuilds itself in seconds - that is the "automation".
"""

import argparse
import html
import json
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
DATA, OUT = HERE / "data", HERE / "output"
QUARTER_START = "2027-01-01"
PRIORITY = ["Declining", "Never activated", "Untapped"]   # most urgent first


# ---------------------------------------------------------------- 1. READ
def load():
    clients = pd.read_csv(DATA / "clients.csv")
    acts = pd.read_csv(DATA / "activations.csv", parse_dates=["planned_date", "completed_date"])
    orders = pd.read_csv(DATA / "orders.csv", parse_dates=["order_date"])
    orders["activation_id"] = orders["activation_id"].fillna("")
    return clients, acts, orders


# ---------------------------------------------------------------- 2. CHECK
def activation_status(acts, as_of):
    t = pd.Timestamp(as_of)

    def status(r):
        if r.cancelled == "Yes":
            return "Cancelled"
        if pd.notna(r.completed_date) and r.completed_date <= t:
            return "Completed"
        if r.planned_date < t:
            return "Overdue"
        if r.planned_date <= t + timedelta(days=7):
            return "Due this week"
        return "Upcoming"

    acts = acts.copy()
    acts["status"] = acts.apply(status, axis=1)
    acts["days_overdue"] = ((t - acts.planned_date).dt.days).where(acts.status == "Overdue", 0)
    return acts


# ---------------------------------------------------------------- 3. MEASURE
def activation_results(acts, orders):
    rev = orders[orders.activation_id != ""].groupby("activation_id").agg(
        orders=("order_id", "count"), revenue_bdt=("revenue_bdt", "sum"))
    acts = acts.merge(rev, left_on="activation_id", right_index=True, how="left")
    acts[["orders", "revenue_bdt"]] = acts[["orders", "revenue_bdt"]].fillna(0).astype(int)
    acts["return_per_taka"] = (acts.revenue_bdt / acts.budget_bdt).round(2)
    return acts


# ---------------------------------------------------------------- 4. FLAG
def trend_ready(orders, as_of):
    """True only if the order data covers all 56 days that the trend compares."""
    t = pd.Timestamp(as_of)
    first_day_needed = t - timedelta(days=55)
    return pd.Timestamp(QUARTER_START) <= first_day_needed and orders.order_date.max() >= t


def account_health(clients, acts, orders, as_of):
    t = pd.Timestamp(as_of)
    recent = orders[(orders.order_date > t - timedelta(days=28)) & (orders.order_date <= t)]
    before = orders[(orders.order_date > t - timedelta(days=56)) & (orders.order_date <= t - timedelta(days=28))]
    q = orders[orders.order_date <= t]

    h = clients.set_index("client_id").copy()
    h["q1_revenue_bdt"] = q.groupby("client_id").revenue_bdt.sum()
    h["last_4wk_bdt"] = recent.groupby("client_id").revenue_bdt.sum()
    h["prev_4wk_bdt"] = before.groupby("client_id").revenue_bdt.sum()
    h["activations_done"] = acts[acts.status == "Completed"].groupby("client_id").size()
    h = h.fillna({"q1_revenue_bdt": 0, "last_4wk_bdt": 0, "prev_4wk_bdt": 0, "activations_done": 0})
    h[["q1_revenue_bdt", "last_4wk_bdt", "prev_4wk_bdt", "activations_done"]] = \
        h[["q1_revenue_bdt", "last_4wk_bdt", "prev_4wk_bdt", "activations_done"]].astype(int)

    h["change_pct"] = ((h.last_4wk_bdt - h.prev_4wk_bdt) / h.prev_4wk_bdt.replace(0, float("nan")).astype(float) * 100).round(1)
    if not trend_ready(orders, as_of):      # a half-empty period would fake a rise or a drop
        h["change_pct"] = float("nan")
    h["revenue_per_employee"] = (h.q1_revenue_bdt / h.employees).round(1)
    low_spend = h.revenue_per_employee.quantile(0.25)
    big = h.employees.quantile(0.5)

    def flag(r):
        if r.activations_done == 0:
            return "Never activated"
        if pd.notna(r.change_pct) and r.change_pct <= -20:
            return "Declining"
        if r.employees >= big and r.revenue_per_employee <= low_spend:
            return "Untapped"
        if pd.notna(r.change_pct) and r.change_pct >= 20:
            return "Growing"
        return "Stable"

    actions = {
        "Never activated": "Book a first activation (office stall or sampling day)",
        "Declining": "Call the account; run a discount code drop to win staff back",
        "Untapped": "Large workforce, low spend: plan a wellness week to lift awareness",
        "Growing": "Keep momentum: schedule the next activation and ask for referrals",
        "Stable": "No action needed this week",
    }
    h["health"] = h.apply(flag, axis=1)
    h["suggested_action"] = h.health.map(actions)
    return h.reset_index()


# ---------------------------------------------------------------- 5. WRITE
def kpis(acts, health, orders, as_of):
    due = acts[acts.planned_date <= pd.Timestamp(as_of)]
    due = due[due.status != "Cancelled"]
    done = acts[acts.status == "Completed"]
    return {
        "as_of": as_of.strftime("%d %b %Y"),
        "clients": len(health),
        "activations": len(acts),
        "completed": int((acts.status == "Completed").sum()),
        "overdue": int((acts.status == "Overdue").sum()),
        "due_week": int((acts.status == "Due this week").sum()),
        "completion_rate": round(len(done) / max(len(due), 1) * 100, 1),
        "q1_revenue": int(orders[orders.order_date <= pd.Timestamp(as_of)].revenue_bdt.sum()),
        "activation_roi": round(done.revenue_bdt.sum() / max(done.budget_bdt.sum(), 1), 2),
        "health": health.health.value_counts().to_dict(),
    }


def write_excel(path, k, acts, health):
    summary = pd.DataFrame([
        ("Report date", k["as_of"]), ("Corporate clients", k["clients"]),
        ("Activations planned in Q1", k["activations"]), ("Completed", k["completed"]),
        ("Overdue", k["overdue"]), ("Due in the next 7 days", k["due_week"]),
        ("Completion rate (of those due)", f'{k["completion_rate"]}%'),
        ("Q1 revenue so far (BDT)", f'{k["q1_revenue"]:,}'),
        ("Revenue per 1 BDT of activation budget", k["activation_roi"]),
    ] + [(f"Accounts: {s}", n) for s, n in k["health"].items()], columns=["Metric", "Value"])

    a_cols = ["activation_id", "company", "type", "planned_date", "owner", "status",
              "days_overdue", "budget_bdt", "orders", "revenue_bdt", "return_per_taka"]
    a = acts.sort_values(["status", "planned_date"])[a_cols]
    overdue = a[a.status == "Overdue"].sort_values("days_overdue", ascending=False)
    week = a[a.status == "Due this week"].sort_values("planned_date")
    h_cols = ["client_id", "company", "industry", "city", "employees", "account_manager",
              "q1_revenue_bdt", "prev_4wk_bdt", "last_4wk_bdt", "change_pct",
              "activations_done", "health", "suggested_action"]
    hh = health.sort_values("q1_revenue_bdt", ascending=False)[h_cols]
    opps = hh[hh.health.isin(PRIORITY)].copy()
    opps["_p"] = opps.health.map({h: i for i, h in enumerate(PRIORITY)})
    opps = opps.sort_values(["_p", "employees"], ascending=[True, False]).drop(columns="_p")
    by_type = (acts[acts.status == "Completed"].groupby("type")
               .agg(completed=("activation_id", "count"), budget_bdt=("budget_bdt", "sum"),
                    revenue_bdt=("revenue_bdt", "sum")).reset_index())
    by_type["return_per_taka"] = (by_type.revenue_bdt / by_type.budget_bdt).round(2)
    by_type = by_type.sort_values("return_per_taka", ascending=False)

    sheets = {"Summary": summary, "Overdue": overdue, "Due this week": week,
              "Action list": opps, "Account health": hh, "Activation types": by_type,
              "All activations": a}
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name, index=False)

    # make it look like a report, not a data dump
    wb = load_workbook(path)
    # same palette as the dashboard: blue headers, red only for overdue, light grey for flags to act on
    head = PatternFill("solid", fgColor="1F4E79")
    colours = {"Overdue": "F6D5D1", "Declining": "E3E7EB", "Never activated": "E3E7EB",
               "Untapped": "E3E7EB"}
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for c in ws[1]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), head
            c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 30
        for i, col in enumerate(ws.columns, 1):
            width = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 60)
            if ws.title != "Summary":
                for c in col[1:]:
                    if isinstance(c.value, (int, float)) and "pct" not in str(col[0].value) \
                            and "per" not in str(col[0].value):
                        c.number_format = "#,##0"
                    if hasattr(c.value, "year"):
                        c.number_format = "dd mmm yyyy"
        ref = f"A2:{get_column_letter(ws.max_column)}{ws.max_row}"
        for word, colour in colours.items():
            for col in ws.iter_cols(min_row=1, max_row=1):
                if col[0].value in ("status", "health"):
                    L = col[0].column_letter
                    ws.conditional_formatting.add(
                        f"{L}2:{L}{ws.max_row}",
                        CellIsRule(operator="equal", formula=[f'"{word}"'], fill=PatternFill("solid", fgColor=colour)))
        if ws.max_row > 1 and ws.title != "Summary":
            ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    wb["Summary"].column_dimensions["A"].width = 42
    wb.save(path)
    return by_type, opps, overdue, week


def write_email(path, k, overdue, week, opps):
    top_overdue = "\n".join(f"  - {r.company}: {r.type} ({r.days_overdue} days late, owner {r.owner})"
                            for r in overdue.head(5).itertuples()) or "  - None"
    top_week = "\n".join(f"  - {r.planned_date:%a %d %b}: {r.type} at {r.company} ({r.owner})"
                         for r in week.head(5).itertuples()) or "  - None"
    top_opps = "\n".join(f"  - {r.company} ({r.health}): {r.suggested_action}"
                         for r in opps.head(5).itertuples())
    text = f"""Subject: Weekly activation update - {k['as_of']}

Hi team,

Here is this week's activation summary (as of {k['as_of']}):

  - {k['completed']} of {k['activations']} Q1 activations completed ({k['completion_rate']}% of those due)
  - {k['overdue']} overdue, {k['due_week']} due in the next 7 days
  - Q1 revenue so far: BDT {k['q1_revenue']:,}
  - Every 1 BDT spent on activations brought back BDT {k['activation_roi']} in orders

Most overdue:
{top_overdue}

Coming up this week:
{top_week}

Accounts that need attention:
{top_opps}

The full report (Excel) and dashboard are attached.

Thanks,
Activation Tracker (auto-generated)
"""
    path.write_text(text, encoding="utf-8")


def write_dashboard(path, k, acts, health, orders, by_type, opps, overdue, as_of):
    t = pd.Timestamp(as_of)
    o = orders[orders.order_date <= t].copy()
    # 7-day weeks counted from 1 Jan; an unfinished last week is left out so the line doesn't fake a drop
    start = pd.Timestamp(QUARTER_START)
    o["week"] = start + pd.to_timedelta((o.order_date - start).dt.days // 7 * 7, unit="D")
    full_weeks = (t - start).days // 7 if (t - start).days % 7 != 6 else (t - start).days // 7 + 1
    o = o[o.week < start + pd.Timedelta(days=7 * full_weeks)]
    weekly = o.groupby("week").revenue_bdt.sum()
    completed_ids = acts.loc[acts.status == "Completed", "activation_id"]   # skip cancelled and overdue ones
    weekly_act = o[o.activation_id.isin(completed_ids)].groupby("week").revenue_bdt.sum().reindex(weekly.index, fill_value=0)
    status_order = ["Completed", "Overdue", "Due this week", "Upcoming", "Cancelled"]
    status = acts.status.value_counts().reindex(status_order, fill_value=0)
    health_order = ["Growing", "Stable", "Untapped", "Declining", "Never activated"]
    hc = health.health.value_counts().reindex(health_order, fill_value=0)
    manager = (acts[acts.status.isin(["Completed", "Overdue"])]
               .groupby(["owner", "status"]).size().unstack(fill_value=0)
               .reindex(columns=["Completed", "Overdue"], fill_value=0).sort_index())
    need = int(sum(hc.get(h, 0) for h in PRIORITY))

    data = {
        "weeks": [d.strftime("%d %b") for d in weekly.index],
        "weekly": [int(x) for x in weekly], "weekly_act": [int(x) for x in weekly_act],
        "status_labels": status_order, "status": [int(x) for x in status],
        "health_labels": health_order, "health": [int(x) for x in hc],
        "types": by_type.type.tolist(), "type_roi": by_type.return_per_taka.tolist(),
        "managers": manager.index.tolist(), "m_done": manager.Completed.tolist(),
        "m_overdue": manager.Overdue.tolist(),
        "big_status": str(k["completed"]), "big_health": str(need),
    }
    esc = html.escape

    # ---- chart titles that state the finding, worked out from this week's numbers
    titles = {}
    late = overdue.head(10)
    if len(late):
        top = late.iloc[0]
        titles["overdue"] = (f"{k['overdue']} activations are overdue; the oldest is a {top.type.lower()} "
                             f"at {esc(top.company)}, {top.days_overdue} days late")
    else:
        titles["overdue"] = "No activations are overdue"
    m = manager.assign(total=manager.Completed + manager.Overdue)
    m = m[m.total > 0]
    if len(m) and m.Overdue.sum():
        share = m.Overdue / m.total
        w = share.idxmax()
        titles["mgr"] = (f"{esc(w)} has the highest overdue share: {int(m.loc[w, 'Overdue'])} of "
                         f"{int(m.loc[w, 'total'])} ({share[w] * 100:.0f}%)")
    else:
        titles["mgr"] = "No account manager has overdue activations"
    if need:
        biggest = hc[PRIORITY].idxmax()
        titles["accounts"] = (f"{need} of {k['clients']} accounts need action; "
                              f"{biggest.lower()} is the largest group ({int(hc[biggest])})")
    else:
        titles["accounts"] = "No account needs action this week"
    if len(by_type):
        best, worst = by_type.iloc[0], by_type.iloc[-1]
        titles["types"] = (f"{best.type}s return BDT {best.return_per_taka:.2f} per 1 BDT spent; "
                           f"{worst.type.lower()}s return {worst.return_per_taka:.2f}" +
                           (", less than they cost" if worst.return_per_taka < 1 else ""))
    else:
        titles["types"] = "No activation has been completed yet"
    if weekly.sum():
        titles["weekly"] = (f"Completed activations drove {weekly_act.sum() / weekly.sum() * 100:.0f}% "
                            f"of full-week revenue")
    else:
        titles["weekly"] = "No full week of orders yet"
    titles["status"] = f"{k['completed']} of {k['activations']} activations completed, {k['overdue']} overdue"

    oldest = f", the oldest {late.iloc[0].days_overdue} days late" if len(late) else ""
    lede = (f"{k['completion_rate']}% of due activations are done and <span class='red'>{k['overdue']} are "
            f"overdue</span>{oldest}. {need} accounts need action. Each 1 BDT of activation budget "
            f"returned BDT {k['activation_roi']:.2f} in orders.")

    # ---- tables
    late_rows = "".join(
        f"<tr><td class='co'>{esc(r.company)}</td><td>{esc(r.type)}</td><td>{esc(r.owner)}</td>"
        f"<td class='num'>{r.planned_date:%d %b}</td><td class='num red'>{r.days_overdue}</td></tr>"
        for r in late.itertuples()) or "<tr><td colspan='5'>None</td></tr>"
    acc_rows = "".join(
        f"<tr><td class='co'>{esc(r.company)}</td><td>{esc(r.industry)}</td>"
        f"<td class='num'>{r.employees:,}</td>"
        f"<td><span class='flag {r.health.split()[0].lower()}'>{r.health}</span></td>"
        f"<td class='num'>{'&ndash;' if pd.isna(r.change_pct) else f'{r.change_pct:+.0f}%'}</td>"
        f"<td class='act'>{esc(r.suggested_action)}</td></tr>"
        for r in opps.groupby("health", sort=False).head(4).itertuples()) or \
        "<tr><td colspan='6'>None</td></tr>"

    # ---- thin count bars (in place of the two doughnuts): same counts, easier to compare
    def strip(labels, values, classes):
        total = max(sum(values), 1)
        bar = "".join(f"<i class='{c}' style='width:{v / total * 100:.2f}%' title='{l}: {v}'></i>"
                      for l, v, c in zip(labels, values, classes) if v)
        key = "".join(f"<li><i class='{c}'></i>{l} <b>{v}</b></li>" for l, v, c in zip(labels, values, classes))
        return f"<div class='strip' aria-hidden='true'>{bar}</div><ul class='key'>{key}</ul>"

    status_strip = strip(status_order, data["status"], ["acc", "red", "g1", "g2", "g3"])
    flag_order = ["Declining", "Never activated", "Untapped", "Growing", "Stable"]
    flag_strip = strip(flag_order, [int(hc[f]) for f in flag_order], ["acc", "acc2", "acc3", "g2", "g3"])

    # Chart.js is embedded so the dashboard opens offline, with no internet
    chartjs = (HERE / "vendor" / "chart.umd.min.js").read_text(encoding="utf-8")
    fill = {
        "CHARTJS": chartjs, "AS_OF": k["as_of"], "CLIENTS": str(k["clients"]), "LEDE": lede,
        "COMPLETED": str(k["completed"]), "ACTIVATIONS": str(k["activations"]),
        "RATE": str(k["completion_rate"]), "OVERDUE": str(k["overdue"]), "DUE": str(k["due_week"]),
        "REVENUE": f"{k['q1_revenue'] / 1e6:.1f}", "ROI": f"{k['activation_roi']:.2f}",
        "LATE_ROWS": late_rows, "ACC_ROWS": acc_rows, "LATE_SHOWN": str(len(late)),
        "STATUS_STRIP": status_strip, "FLAG_STRIP": flag_strip, "DATA": json.dumps(data),
        **{f"T_{key.upper()}": text for key, text in titles.items()},
    }
    page = DASHBOARD_TEMPLATE
    for key, value in fill.items():
        page = page.replace("{{" + key + "}}", value)
    path.write_text(page, encoding="utf-8")


# The page itself. Placeholders like {{AS_OF}} are filled in by write_dashboard().
# One accent (blue), greys for everything else, red only for overdue.
DASHBOARD_TEMPLATE = """<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Activation Tracker &middot; {{AS_OF}}</title>
<script>{{CHARTJS}}</script>
<style>
:root{
 --bg:#fafaf8; --ink:#1f2328; --text-2:#57606a; --text-3:#6e7781; --rule:#d8dee4; --faint:#eef1f4;
 --acc:#1f4e79; --acc2:#5b80a5; --acc3:#a9bfd6; --g1:#8c959f; --g2:#c4cbd2; --g3:#e3e7eb; --red:#b42318;
 --sans:"Segoe UI",system-ui,-apple-system,"Helvetica Neue",Arial,sans-serif;
}
*{box-sizing:border-box}
html{background:var(--bg)}
body{margin:0;color:var(--ink);font:14px/1.5 var(--sans)}
.wrap{max-width:1200px;margin:0 auto;padding:28px 32px 48px}
.num,.kpi b{font-variant-numeric:tabular-nums}
.red{color:var(--red)}

header{display:flex;justify-content:space-between;align-items:baseline;gap:16px;
 border-bottom:1px solid var(--ink);padding-bottom:10px}
h1{font-size:20px;font-weight:600;margin:0}
header p{margin:0;color:var(--text-2);font-size:13px}
.lede{font-size:17px;line-height:1.5;margin:18px 0 18px;max-width:900px}

.kpis{display:grid;grid-template-columns:repeat(6,1fr);border-top:1px solid var(--rule);border-bottom:1px solid var(--rule)}
.kpi{padding:12px 14px;border-left:1px solid var(--rule)}
.kpi:first-child{border-left:0;padding-left:0}
.kpi span{display:block;font-size:12px;color:var(--text-2);min-height:2.7em}
.kpi b{display:block;font-size:26px;font-weight:600;line-height:1.15;margin-top:4px}
.kpi small{color:var(--text-3);font-size:12px}
.kpi.late b{color:var(--red)}

section{padding:24px 0;border-bottom:1px solid var(--rule);min-width:0}
.row{display:grid;gap:32px}
.row.main{grid-template-columns:2fr 1fr}
.row.half{grid-template-columns:1fr 1fr}
.row > section{border-bottom:0;padding-bottom:0}
.block{border-bottom:1px solid var(--rule);padding-bottom:24px}
h2{font-size:16px;font-weight:600;line-height:1.35;margin:0 0 2px}
h3{font-size:14px;font-weight:600;line-height:1.35;margin:0 0 2px}
.sub{font-size:12.5px;color:var(--text-2);margin:0 0 12px}
.chart{position:relative}
.chart.big{height:320px}
.chart.small{height:200px}

table{width:100%;border-collapse:collapse;font-size:13px}
th{font-size:12px;color:var(--text-2);font-weight:600;text-align:left;padding:6px 8px;border-bottom:1px solid var(--ink)}
td{padding:7px 8px;border-bottom:1px solid var(--faint);vertical-align:top}
th.num,td.num{text-align:right}
tbody tr:hover{background:var(--faint)}
td.co{font-weight:600}
td.act{color:var(--text-2)}
.flag{white-space:nowrap}
.flag.declining{color:var(--acc);font-weight:600}

.strip{display:flex;height:12px;margin:4px 0 8px;background:var(--g3)}
.strip i{display:block;height:100%}
.strip i + i{border-left:2px solid var(--bg)}
.key{list-style:none;margin:0 0 14px;padding:0;display:flex;flex-wrap:wrap;gap:4px 16px;font-size:12.5px;color:var(--text-2)}
.key li{display:flex;align-items:center;gap:6px}
.key i{display:inline-block;width:10px;height:10px}
.key b{color:var(--ink);font-weight:600}
.acc{background:var(--acc)}.acc2{background:var(--acc2)}.acc3{background:var(--acc3)}
.g1{background:var(--g1)}.g2{background:var(--g2)}.g3{background:var(--g3)}
i.red{background:var(--red)}

footer{display:flex;justify-content:space-between;gap:16px;margin-top:16px;font-size:12px;color:var(--text-3)}

@media (max-width:960px){
 .kpis{grid-template-columns:repeat(3,1fr)}
 .kpi:nth-child(4){border-left:0;padding-left:0}
 .kpi:nth-child(-n+3){border-bottom:1px solid var(--rule)}
 .row.main,.row.half{grid-template-columns:1fr;gap:0}
 .row > section + section{border-top:1px solid var(--rule)}
}
@media (max-width:600px){
 .wrap{padding:20px 16px 36px}
 header{flex-direction:column;gap:2px}
 .kpis{grid-template-columns:repeat(2,1fr)}
 .kpi{border-left:0!important;padding-left:0!important;border-bottom:1px solid var(--rule)}
 .tbl{overflow-x:auto} .tbl table{min-width:640px}
}
@media print{html{background:#fff}.wrap{padding:0}section{break-inside:avoid}}
</style></head><body><div class="wrap">

<header>
 <h1>Activation Tracker &middot; weekly report</h1>
 <p>Q1 2027 &middot; as of {{AS_OF}} &middot; {{CLIENTS}} corporate clients &middot; sample data</p>
</header>

<p class="lede">{{LEDE}}</p>

<div class="kpis" role="list">
 <div class="kpi" role="listitem"><span>Activations completed</span><b>{{COMPLETED}}</b><small>of {{ACTIVATIONS}} planned</small></div>
 <div class="kpi" role="listitem"><span>Completion rate, of those due</span><b>{{RATE}}%</b></div>
 <div class="kpi late" role="listitem"><span>Overdue</span><b>{{OVERDUE}}</b></div>
 <div class="kpi" role="listitem"><span>Due in the next 7 days</span><b>{{DUE}}</b></div>
 <div class="kpi" role="listitem"><span>Q1 revenue so far (BDT)</span><b>{{REVENUE}}M</b></div>
 <div class="kpi" role="listitem"><span>Revenue per 1 BDT of budget</span><b>{{ROI}}</b></div>
</div>

<div class="row main block">
 <section>
  <h2>{{T_OVERDUE}}</h2>
  <p class="sub">The {{LATE_SHOWN}} most overdue activations. The full list is on the Overdue sheet of the Excel report.</p>
  <div class="tbl"><table id="overdue">
   <thead><tr><th>Company</th><th>Activation</th><th>Owner</th><th class="num">Planned</th><th class="num">Days late</th></tr></thead>
   <tbody>{{LATE_ROWS}}</tbody></table></div>
 </section>
 <section>
  <h3>{{T_MGR}}</h3>
  <p class="sub">Activations due so far, by account manager.</p>
  <div class="chart small" style="height:300px"><canvas id="mgr" role="img" aria-label="Stacked bars of completed and overdue activations by account manager"></canvas></div>
 </section>
</div>

<section>
 <h2>{{T_ACCOUNTS}}</h2>
 <p class="sub">Every client gets one flag. &ldquo;Last 4 wks&rdquo; is the change in revenue against the four weeks before.</p>
 {{FLAG_STRIP}}
 <div class="tbl"><table id="accounts">
  <thead><tr><th>Company</th><th>Industry</th><th class="num">Staff</th><th>Flag</th><th class="num">Last 4 wks</th><th>Suggested action</th></tr></thead>
  <tbody>{{ACC_ROWS}}</tbody></table></div>
</section>

<section>
 <h2>{{T_TYPES}}</h2>
 <p class="sub">Revenue from completed activations &divide; their budget, by type. The dashed line at 1 is break-even.</p>
 <div class="chart big"><canvas id="types" role="img" aria-label="Bar chart of revenue per 1 BDT of budget by activation type"></canvas></div>
</section>

<div class="row half block">
 <section>
  <h3>{{T_WEEKLY}}</h3>
  <p class="sub">Weekly revenue, BDT, full weeks only.</p>
  <div class="chart small"><canvas id="weekly" role="img" aria-label="Line chart of weekly revenue"></canvas></div>
 </section>
 <section>
  <h3>{{T_STATUS}}</h3>
  <p class="sub">All activations planned this quarter.</p>
  {{STATUS_STRIP}}
 </section>
</div>

<footer><span>Generated by tracker.py from the files in data/. Re-run any week: python tracker.py --as-of YYYY-MM-DD</span>
<span>All companies, people and figures are fictional.</span></footer>
</div>

<script>
const D = {{DATA}};
const css = n => getComputedStyle(document.documentElement).getPropertyValue(n).trim();
const C = {ink: css('--ink'), t2: css('--text-2'), rule: css('--faint'), acc: css('--acc'),
           g1: css('--g1'), g2: css('--g2'), red: css('--red'), bg: css('--bg')};
Chart.defaults.font.family = css('--sans');
Chart.defaults.font.size = 12;
Chart.defaults.color = C.t2;
Chart.defaults.maintainAspectRatio = false;
Chart.defaults.animation = matchMedia('(prefers-reduced-motion: reduce)').matches ? false : {duration: 300};
Chart.defaults.plugins.legend.position = 'bottom';
Chart.defaults.plugins.legend.align = 'start';
Chart.defaults.plugins.legend.labels.boxWidth = 10;
Chart.defaults.plugins.legend.labels.boxHeight = 10;
Chart.defaults.plugins.tooltip.backgroundColor = C.ink;
Chart.defaults.plugins.tooltip.cornerRadius = 0;
const grid = {color: C.rule, drawTicks: false}, noGrid = {display: false};
const money = v => v >= 1e6 ? (v / 1e6).toFixed(0) + 'M' : v >= 1e3 ? Math.round(v / 1e3) + 'k' : v;

// main chart: return per taka by activation type
const breakEven = {id: 'breakEven', afterDatasetsDraw(ch) {
 const x = ch.scales.x.getPixelForValue(1), a = ch.chartArea, g = ch.ctx;
 g.save(); g.strokeStyle = C.ink; g.setLineDash([4, 3]); g.lineWidth = 1;
 g.beginPath(); g.moveTo(x, a.top); g.lineTo(x, a.bottom); g.stroke();
 g.setLineDash([]); g.fillStyle = C.t2; g.font = '11px ' + css('--sans'); g.fillText('break-even', x + 4, a.bottom - 4);
 g.restore();}};
const valueLabels = {id: 'valueLabels', afterDatasetsDraw(ch) {
 const g = ch.ctx; g.save(); g.fillStyle = C.ink; g.font = '600 12px ' + css('--sans'); g.textBaseline = 'middle';
 ch.getDatasetMeta(0).data.forEach((bar, i) => g.fillText(D.type_roi[i].toFixed(2), bar.x + 6, bar.y));
 g.restore();}};
new Chart(document.getElementById('types'), {type: 'bar', plugins: [breakEven, valueLabels],
 data: {labels: D.types, datasets: [{label: 'BDT back per 1 BDT', data: D.type_roi,
  backgroundColor: D.type_roi.map((v, i) => i === 0 ? C.acc : C.g1), barPercentage: .72}]},
 options: {indexAxis: 'y', layout: {padding: {right: 40}}, plugins: {legend: {display: false},
   tooltip: {callbacks: {label: c => ' ' + c.parsed.x.toFixed(2) + ' BDT back per 1 BDT'}}},
  scales: {x: {beginAtZero: true, grid, border: {display: false}},
           y: {grid: noGrid, border: {color: C.ink}, ticks: {color: C.ink, font: {size: 13}}}}}});

// supporting: completed vs overdue by manager (red only for overdue)
new Chart(document.getElementById('mgr'), {type: 'bar',
 data: {labels: D.managers, datasets: [
  {label: 'Completed', data: D.m_done, backgroundColor: C.g2, barPercentage: .65},
  {label: 'Overdue', data: D.m_overdue, backgroundColor: C.red, barPercentage: .65}]},
 options: {indexAxis: 'y', plugins: {tooltip: {mode: 'index'}},
  scales: {x: {stacked: true, grid, border: {display: false}},
           y: {stacked: true, grid: noGrid, border: {color: C.ink}, ticks: {color: C.ink}}}}});

// supporting: weekly revenue
new Chart(document.getElementById('weekly'), {type: 'line',
 data: {labels: D.weeks, datasets: [
  {label: 'All orders', data: D.weekly, borderColor: C.g1, backgroundColor: C.g1, borderWidth: 2, pointRadius: 0, pointHoverRadius: 3, tension: .2},
  {label: 'Linked to a completed activation', data: D.weekly_act, borderColor: C.acc, backgroundColor: C.acc, borderWidth: 2, pointRadius: 0, pointHoverRadius: 3, tension: .2}]},
 options: {interaction: {mode: 'index', intersect: false},
  plugins: {tooltip: {callbacks: {label: c => ' ' + c.dataset.label + ': BDT ' + c.parsed.y.toLocaleString()}}},
  scales: {x: {grid: noGrid, border: {color: C.ink}, ticks: {maxRotation: 0, autoSkip: true, maxTicksLimit: 6}},
           y: {beginAtZero: true, grid, border: {display: false}, ticks: {callback: money}}}}});
</script></body></html>"""


def main():
    p = argparse.ArgumentParser(description="Build the weekly activation report.")
    p.add_argument("--as-of", default="2027-03-15", help="report date, YYYY-MM-DD")
    as_of = date.fromisoformat(p.parse_args().as_of)
    OUT.mkdir(exist_ok=True)

    clients, acts, orders = load()                                   # 1
    acts = activation_status(acts, as_of)                            # 2
    acts = activation_results(acts, orders[orders.order_date <= pd.Timestamp(as_of)])  # 3
    acts = acts.merge(clients[["client_id", "company"]], on="client_id")
    health = account_health(clients, acts, orders, as_of)            # 4
    k = kpis(acts, health, orders, as_of)

    stamp = as_of.isoformat()                                        # 5
    xlsx = OUT / f"weekly_report_{stamp}.xlsx"
    by_type, opps, overdue, week = write_excel(xlsx, k, acts, health)
    write_email(OUT / f"weekly_email_{stamp}.txt", k, overdue, week, opps)
    write_dashboard(OUT / f"dashboard_{stamp}.html", k, acts, health, orders, by_type, opps, overdue, as_of)

    print(f"Report as of {k['as_of']}")
    print(f"  {k['completed']}/{k['activations']} activations completed, {k['overdue']} overdue, {k['due_week']} due this week")
    print(f"  Accounts: {k['health']}")
    if not trend_ready(orders, as_of):
        print("  Note: the orders do not cover the full 8 weeks to this date, so no account is marked Growing or Declining")
    print(f"Files written to {OUT}/:")
    for f in sorted(OUT.glob(f"*{stamp}*")):
        print("  ", f.name)


if __name__ == "__main__":
    main()
