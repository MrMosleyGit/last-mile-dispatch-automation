"""
Generate a synthetic Day of Ops Plan for the dispatch automation demo.

All data here is fictional. Company, facility, delivery partners, route codes,
and package counts are invented for portfolio demonstration purposes only.
"""

import random
import pandas as pd

random.seed(7)

FACILITY = "RDC-7"
PLAN_DATE = "2026-05-30"
CYCLE = "Cycle 1"

# Fictional delivery service partners (DSPs) with 4-letter codes
DSPS = ["SMDC", "VNGD", "RVSC", "PNCL", "CRSC", "BCRP"]
DSP_NAMES = {
    "SMDC": "Summit Delivery Co",
    "VNGD": "Vanguard Logistics",
    "RVSC": "Riverside Couriers",
    "PNCL": "Pinnacle Freight",
    "CRSC": "Crossroads Carriers",
    "BCRP": "Beacon Route Partners",
}

# A virtual, in-station-only partner that must be filtered out of all on-road
# outputs. Demonstrates a business-rule data-cleaning step.
VIRTUAL_DSP = "ISVP"  # In-Station Virtual Pickup

WAVES = ["09:45", "10:15", "10:45", "11:15", "11:45"]
STAGING_LETTERS = list("ABCDEFGHJKLMNPQRST")
SERVICE_TYPES = ["Standard", "Standard", "Standard", "Same-Day", "Subscribe & Save"]
ZONE_PREFIX = ["NV", "NV", "NV", "AZ", "UT"]

rows = []
route_seq = 1000

for wave in WAVES:
    # vary how many routes go out per wave
    n_routes = random.randint(10, 16)
    for _ in range(n_routes):
        dsp = random.choice(DSPS)
        letter = random.choice(STAGING_LETTERS)
        dock = random.randint(1, 8)
        route_seq += 1
        route_code = f"CX-{route_seq}"
        staging = f"{letter}{dock}"
        packages = random.randint(140, 320)
        zones = random.randint(1, 4)
        duration = round(random.uniform(7.5, 10.5), 1)
        service = random.choice(SERVICE_TYPES)
        rows.append({
            "Route Code": route_code,
            "DSP": dsp,
            "Wave": wave,
            "Staging": staging,
            "Packages": packages,
            "Zones": zones,
            "Planned Duration (hrs)": duration,
            "Service Type": service,
        })

# Inject some virtual in-station pickup rows that should be excluded downstream
for _ in range(4):
    route_seq += 1
    rows.append({
        "Route Code": f"IS-{route_seq}",
        "DSP": VIRTUAL_DSP,
        "Wave": random.choice(WAVES),
        "Staging": "Z0",
        "Packages": random.randint(20, 60),
        "Zones": 0,
        "Planned Duration (hrs)": 0.0,
        "Service Type": "In-Station",
    })

random.shuffle(rows)
df = pd.DataFrame(rows)

# Write a metadata header block plus the raw route table, mimicking the messy
# shape of a real day-of-ops export (header rows above the actual data grid).
with pd.ExcelWriter("sample_day_of_ops_plan.xlsx", engine="openpyxl") as xl:
    meta = pd.DataFrame({
        "Field": ["Facility", "Plan Date", "Cycle", "Generated"],
        "Value": [FACILITY, PLAN_DATE, CYCLE, "Automated export"],
    })
    meta.to_excel(xl, sheet_name="Ops Plan", index=False, startrow=0)
    df.to_excel(xl, sheet_name="Ops Plan", index=False, startrow=6)

print(f"Wrote sample_day_of_ops_plan.xlsx with {len(df)} raw rows "
      f"({sum(df['DSP']==VIRTUAL_DSP)} virtual rows to be filtered)")
