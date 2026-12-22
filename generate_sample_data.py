"""
Step 1 - Create SAMPLE data.

This script makes up realistic-looking but completely FAKE data, so the
tracker has something to work with. No real company or client data is used.

It writes three files into the data/ folder:
  clients.csv      - 250 corporate client companies
  activations.csv  - every activation planned for Q1 2027 (Jan-Mar)
  orders.csv       - every online order placed by employees of those clients
"""

import random
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

random.seed(42)
np.random.seed(42)

DATA = Path(__file__).parent / "data"
DATA.mkdir(exist_ok=True)

N_CLIENTS = 250
Q1_START, Q1_END = date(2027, 1, 1), date(2027, 3, 31)
RECORDED_UNTIL = date(2027, 3, 15)   # the sample data is "up to date" as of this day

INDUSTRIES = ["Banking", "Telecom", "Garments", "IT & Software", "Pharma",
              "FMCG", "NGO", "Logistics", "Education", "Energy"]
CITIES = ["Dhaka", "Dhaka", "Dhaka", "Chattogram", "Gazipur", "Narayanganj",
          "Sylhet", "Khulna", "Rajshahi"]
MANAGERS = ["Ayesha", "Rafi", "Nabila", "Tanvir", "Sadia", "Imran"]
ACTIVATION_TYPES = {  # type: typical budget in BDT
    "Office stall": 25000, "Sampling day": 18000, "Webinar": 6000,
    "Email campaign": 3000, "Discount code drop": 8000, "Wellness week": 35000,
}
CATEGORIES = {"Personal care": 650, "Home care": 480, "Food & refreshment": 390}

SYLLABLES = ["Nova", "Delta", "Prime", "Orion", "Sonar", "Meghna", "Padma",
             "Apex", "Crest", "Zenith", "Bengal", "Unity", "Vertex", "Tara",
             "Jamuna", "Summit", "Lumen", "Karnaphuli", "Atlas", "Rupsha"]
SUFFIX = {"Banking": "Bank", "Telecom": "Telecom", "Garments": "Apparels",
          "IT & Software": "Tech", "Pharma": "Pharma", "FMCG": "Foods",
          "NGO": "Foundation", "Logistics": "Logistics",
          "Education": "Academy", "Energy": "Power"}


def make_clients():
    rows, used = [], set()
    for i in range(1, N_CLIENTS + 1):
        industry = random.choice(INDUSTRIES)
        while True:
            name = f"{random.choice(SYLLABLES)} {random.choice(SYLLABLES)} {SUFFIX[industry]}"
            if name not in used and name.split()[0] != name.split()[1]:
                used.add(name)
                break
        employees = int(np.clip(np.random.lognormal(6.3, 0.9), 80, 12000))
        rows.append({
            "client_id": f"C{i:03d}", "company": name, "industry": industry,
            "city": random.choice(CITIES), "employees": employees,
            "account_manager": random.choice(MANAGERS),
            # how keen this client's staff are to buy (hidden "truth")
            "hidden_engagement": round(np.random.beta(2, 5), 3),
            # is this account trending up or down this quarter?
            "hidden_trend": random.choice([-0.5, -0.2, 0, 0, 0.2, 0.4]),
        })
    return pd.DataFrame(rows)


def make_activations(clients):
    rows, n = [], 1
    for c in clients.itertuples():
        k = np.random.choice([0, 1, 2, 3, 4, 5], p=[.08, .22, .30, .22, .12, .06])
        for _ in range(k):
            a_type = random.choice(list(ACTIVATION_TYPES))
            planned = Q1_START + timedelta(days=random.randint(0, 89))
            rows.append({
                "activation_id": f"A{n:04d}", "client_id": c.client_id,
                "type": a_type, "planned_date": planned,
                "owner": c.account_manager,
                "budget_bdt": int(ACTIVATION_TYPES[a_type] * random.uniform(.7, 1.4)),
            })
            # what the team has recorded so far (data is "current" to 15 Mar 2027)
            roll = random.random()
            row = rows[-1]
            row["cancelled"] = "Yes" if roll < .05 else "No"
            done = planned + timedelta(days=random.randint(0, 3))
            row["completed_date"] = done if (roll >= .05 and roll < .88 and done <= RECORDED_UNTIL) else ""
            n += 1
    return pd.DataFrame(rows)


def make_orders(clients, activations):
    rows, n = [], 1
    days = pd.date_range(Q1_START, RECORDED_UNTIL)   # no orders from the future
    act_by_client = activations.groupby("client_id")
    for c in clients.itertuples():
        base = c.employees * c.hidden_engagement * 0.012       # orders per day
        acts = act_by_client.get_group(c.client_id) if c.client_id in act_by_client.groups else None
        for d in days:
            progress = (d.date() - Q1_START).days / 89
            rate = base * (1 + c.hidden_trend * progress)
            linked = None
            if acts is not None:                         # activations cause a spike
                for a in acts.itertuples():
                    gap = (d.date() - a.planned_date).days
                    if 0 <= gap <= 6:
                        rate *= 1.8
                        linked = a.activation_id
            for _ in range(np.random.poisson(max(rate, 0))):
                cat = random.choice(list(CATEGORIES))
                units = random.randint(1, 6)
                rows.append({
                    "order_id": f"O{n:06d}", "client_id": c.client_id,
                    "activation_id": linked if linked and random.random() < .6 else "",
                    "order_date": d.date(), "category": cat, "units": units,
                    "revenue_bdt": int(units * CATEGORIES[cat] * random.uniform(.85, 1.2)),
                })
                n += 1
    return pd.DataFrame(rows)


if __name__ == "__main__":
    clients = make_clients()
    activations = make_activations(clients)
    orders = make_orders(clients, activations)

    clients.drop(columns=["hidden_engagement", "hidden_trend"]).to_csv(DATA / "clients.csv", index=False)
    activations.to_csv(DATA / "activations.csv", index=False)
    orders.to_csv(DATA / "orders.csv", index=False)

    print(f"Sample data created in {DATA}/")
    print(f"  {len(clients):>6,} clients")
    print(f"  {len(activations):>6,} activations planned for Q1 2027")
    print(f"  {len(orders):>6,} orders")
