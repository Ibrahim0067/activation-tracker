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
    head = PatternFill("solid", fgColor="1F3A93")
    colours = {"Overdue": "F8D7DA", "Declining": "F8D7DA", "Never activated": "FFF3CD",
               "Untapped": "FFF3CD", "Due this week": "FFF3CD", "Growing": "D4EDDA",
               "Completed": "D4EDDA"}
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


def write_dashboard(path, k, acts, health, orders, by_type, opps, as_of):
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

    data = {
        "weeks": [d.strftime("%d %b") for d in weekly.index],
        "weekly": [int(x) for x in weekly], "weekly_act": [int(x) for x in weekly_act],
        "status_labels": status_order, "status": [int(x) for x in status],
        "health_labels": health_order, "health": [int(x) for x in hc],
        "types": by_type.type.tolist(), "type_roi": by_type.return_per_taka.tolist(),
        "managers": manager.index.tolist(), "m_done": manager.Completed.tolist(),
        "m_overdue": manager.Overdue.tolist(),
    }
    rows = "".join(
        f"<tr><td>{r.company}</td><td>{r.industry}</td><td>{r.employees:,}</td>"
        f"<td><span class='tag {r.health.split()[0].lower()}'>{r.health}</span></td>"
        f"<td>{'' if pd.isna(r.change_pct) else f'{r.change_pct:+.0f}%'}</td>"
        f"<td>{r.suggested_action}</td></tr>"
        for r in opps.groupby("health", sort=False).head(4).itertuples())

    # Chart.js is embedded so the dashboard opens offline, with no internet
    chartjs = (HERE / "vendor" / "chart.umd.min.js").read_text(encoding="utf-8")
    html = f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Activation Tracker - {k['as_of']}</title>
<script>{chartjs}</script>
<style>
 body{{font-family:Segoe UI,Arial,sans-serif;margin:0;background:#f4f6fb;color:#1c2333}}
 header{{background:#1f3a93;color:#fff;padding:22px 32px}}
 header h1{{margin:0;font-size:22px}} header p{{margin:4px 0 0;opacity:.8;font-size:13px}}
 main{{padding:24px 32px;max-width:1240px;margin:auto}}
 .kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:14px}}
 .kpi{{background:#fff;border-radius:10px;padding:14px 16px;box-shadow:0 1px 3px #0001}}
 .kpi b{{display:block;font-size:24px;margin-top:4px}} .kpi span{{font-size:12px;color:#667}}
 .grid{{display:grid;grid-template-columns:2fr 1fr;gap:16px;margin-top:16px}}
 .card{{background:#fff;border-radius:10px;padding:16px;box-shadow:0 1px 3px #0001}}
 .card h2{{font-size:14px;margin:0 0 10px}}
 table{{width:100%;border-collapse:collapse;font-size:13px}}
 td,th{{text-align:left;padding:7px 8px;border-bottom:1px solid #eef}}
 .tag{{padding:2px 8px;border-radius:10px;font-size:12px;white-space:nowrap}}
 .never{{background:#fff3cd}} .untapped{{background:#fff3cd}} .declining{{background:#f8d7da}}
 .note{{font-size:12px;color:#889;margin-top:18px}}
 @media(max-width:800px){{.grid{{grid-template-columns:1fr}}}}
</style></head><body>
<header><h1>Corporate Activation Tracker</h1>
<p>Q1 2027 &middot; report as of {k['as_of']} &middot; {k['clients']} corporate clients &middot; SAMPLE DATA</p></header>
<main>
<div class="kpis">
 <div class="kpi"><span>Activations completed</span><b>{k['completed']} / {k['activations']}</b></div>
 <div class="kpi"><span>Completion rate (of due)</span><b>{k['completion_rate']}%</b></div>
 <div class="kpi"><span>Overdue</span><b style="color:#c0392b">{k['overdue']}</b></div>
 <div class="kpi"><span>Due next 7 days</span><b>{k['due_week']}</b></div>
 <div class="kpi"><span>Q1 revenue (BDT)</span><b>{k['q1_revenue']/1e6:.1f}M</b></div>
 <div class="kpi"><span>Revenue per 1 BDT of budget</span><b>{k['activation_roi']}</b></div>
</div>
<div class="grid">
 <div class="card"><h2>Weekly revenue (BDT, full weeks): total vs. from completed activations</h2><canvas id="weekly" height="120"></canvas></div>
 <div class="card"><h2>Activation status</h2><canvas id="status"></canvas></div>
 <div class="card"><h2>Return per 1 BDT spent, by activation type</h2><canvas id="types" height="120"></canvas></div>
 <div class="card"><h2>Account health</h2><canvas id="health"></canvas></div>
 <div class="card"><h2>Accounts to act on this week</h2>
  <table><tr><th>Company</th><th>Industry</th><th>Staff</th><th>Flag</th><th>Last 4 wks</th><th>Suggested action</th></tr>{rows}</table></div>
 <div class="card"><h2>Completed vs overdue, by account manager</h2><canvas id="mgr" height="260"></canvas></div>
</div>
<p class="note">Auto-generated by tracker.py. All companies, people and figures are fictional sample data.</p>
</main>
<script>
const D = {json.dumps(data)};
const blue='#1f3a93', light='#8fa8e8';
new Chart(document.getElementById('weekly'),{{type:'line',data:{{labels:D.weeks,datasets:[
 {{label:'All orders',data:D.weekly,borderColor:blue,backgroundColor:blue,tension:.3}},
 {{label:'Orders linked to a completed activation',data:D.weekly_act,borderColor:'#27ae60',backgroundColor:'#27ae60',tension:.3}}]}},
 options:{{plugins:{{legend:{{position:'bottom'}}}},scales:{{y:{{beginAtZero:true}}}}}}}});
new Chart(document.getElementById('status'),{{type:'doughnut',data:{{labels:D.status_labels,datasets:[{{data:D.status,
 backgroundColor:['#27ae60','#c0392b','#f1c40f',light,'#bbb']}}]}},options:{{plugins:{{legend:{{position:'bottom'}}}}}}}});
new Chart(document.getElementById('types'),{{type:'bar',data:{{labels:D.types,datasets:[{{label:'BDT returned per 1 BDT',data:D.type_roi,backgroundColor:blue}}]}},
 options:{{indexAxis:'y',plugins:{{legend:{{display:false}}}}}}}});
new Chart(document.getElementById('health'),{{type:'doughnut',data:{{labels:D.health_labels,datasets:[{{data:D.health,
 backgroundColor:['#27ae60',light,'#f1c40f','#c0392b','#e67e22']}}]}},options:{{plugins:{{legend:{{position:'bottom'}}}}}}}});
new Chart(document.getElementById('mgr'),{{type:'bar',data:{{labels:D.managers,datasets:[
 {{label:'Completed',data:D.m_done,backgroundColor:'#27ae60'}},{{label:'Overdue',data:D.m_overdue,backgroundColor:'#c0392b'}}]}},
 options:{{plugins:{{legend:{{position:'bottom'}}}},scales:{{x:{{stacked:true}},y:{{stacked:true}}}}}}}});
</script></body></html>"""
    path.write_text(html, encoding="utf-8")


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
    write_dashboard(OUT / f"dashboard_{stamp}.html", k, acts, health, orders, by_type, opps, as_of)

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
