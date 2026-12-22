# Corporate Activation Tracker

A Python automation that turns raw activation and order data into a **weekly report, a dashboard and a summary email**. One command does all of it.

Companies that sell to corporate clients run **activations** to get those clients' employees buying: office stalls, sampling days, webinars, discount codes and similar events. Someone has to keep track of which activations happened, which are late, what they earned, and which client accounts need attention. This project does that tracking automatically.

![Dashboard](docs/dashboard.png)

> **All data is fictional sample data** created by `generate_sample_data.py`. No real company, client or person is represented.

---

## What it does

| Step | What happens | Where |
|---|---|---|
| 1. Read | Loads 250 clients, 563 planned activations and ~62,000 orders | `data/` |
| 2. Check | Labels each activation *Completed, Overdue, Due this week, Upcoming* or *Cancelled* | `tracker.py` |
| 3. Measure | Revenue per activation, return on each BDT of budget, weekly revenue, revenue per client | `tracker.py` |
| 4. Flag | Labels each account *Growing, Stable, Declining, Untapped* or *Never activated*, with a suggested next action | `tracker.py` |
| 5. Report | Writes a formatted Excel report, an HTML dashboard and a weekly email | `output/` |

### How accounts are flagged
Rules are checked in this order, and the first match wins:
1. **Never activated:** no completed activation this quarter.
2. **Declining:** revenue in the last 4 weeks is at least 20% below the 4 weeks before.
3. **Untapped:** a large workforce (top half by employees) but low spend per employee (bottom quarter).
4. **Growing:** revenue in the last 4 weeks is at least 20% above the 4 weeks before.
5. **Stable:** none of the above.

Growing and Declining need 8 full weeks of orders, so with the sample data they appear for report dates from 25 Feb to 15 Mar 2027.

## Example output (as of 15 Mar 2027)
- 383 of 563 activations completed (84.4% of those due); 64 overdue, 42 due this week
- Every 1 BDT spent on activations brought back about 2.11 BDT in orders
- Email campaigns returned the most per taka; wellness weeks the least
- 112 accounts flagged for action

Files in [`output/`](output/):
- `weekly_report_2027-03-15.xlsx`: 7 sheets (Summary, Overdue, Due this week, Action list, Account health, Activation types, All activations), colour-coded and filterable
- `dashboard_2027-03-15.html`: open in any browser; it works offline
- `weekly_email_2027-03-15.txt`: a ready-to-send summary for the team

## Run it yourself

```bash
pip install -r requirements.txt
python generate_sample_data.py          # creates the sample data (about 10 seconds)
python tracker.py                       # report as of 15 Mar 2027
python tracker.py --as-of 2027-03-01    # the same report for another week
```

Change the date and the whole report rebuilds itself. To use real data, replace the three CSV files in `data/` with files that have the same columns.

## Tools used
Python (pandas, openpyxl), Chart.js, Excel. Built with help from AI tools (Claude).
