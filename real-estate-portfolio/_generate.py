#!/usr/bin/env python3
"""
Meridian Property Group — synthetic real-estate operator data pack generator.

Deterministic (seed=42). Produces 13 CSVs + one multi-tab Excel workbook + README fills.
Stdlib + pandas + numpy + openpyxl only. No faker.

Run: python3 _generate.py
"""

import os
import math
import random
from datetime import date, datetime, timedelta

import numpy as np
import pandas as pd

# ----------------------------------------------------------------------------
# Determinism
# ----------------------------------------------------------------------------
SEED = 42
rng = np.random.default_rng(SEED)
random.seed(SEED)

HERE = os.path.dirname(os.path.abspath(__file__))

START = date(2021, 1, 1)
END = date(2025, 12, 31)


def month_list(start=START, end=END):
    """First-of-month date list, inclusive."""
    out = []
    y, m = start.year, start.month
    while (y, m) <= (end.year, end.month):
        out.append(date(y, m, 1))
        m += 1
        if m > 12:
            m = 1
            y += 1
    return out


MONTHS = month_list()
MONTH_STRS = [d.strftime("%Y-%m-01") for d in MONTHS]


def month_index(d):
    return (d.year - START.year) * 12 + (d.month - START.month)


def add_months(d, n):
    m = d.month - 1 + n
    y = d.year + m // 12
    m = m % 12 + 1
    return date(y, m, 1)


def rnd(a, b, dp=2):
    return round(float(rng.uniform(a, b)), dp)


def choice(seq):
    return seq[int(rng.integers(0, len(seq)))]


# ----------------------------------------------------------------------------
# Reference pools
# ----------------------------------------------------------------------------
MARKETS = {
    "Dallas":       ("TX", 32.7767, -96.7970),
    "Atlanta":      ("GA", 33.7490, -84.3880),
    "Charlotte":    ("NC", 35.2271, -80.8431),
    "Nashville":    ("TN", 36.1627, -86.7816),
    "Phoenix":      ("AZ", 33.4484, -112.0740),
    "Tampa":        ("FL", 27.9506, -82.4572),
    "Austin":       ("TX", 30.2672, -97.7431),
    "Raleigh":      ("NC", 35.7796, -78.6382),
    "Philadelphia": ("PA", 39.9526, -75.1652),
    "Newark":       ("NJ", 40.7357, -74.1724),  # Northern NJ
}

SUBMARKETS = {
    "Dallas":       ["Uptown", "Las Colinas", "Frisco", "Legacy West", "Deep Ellum"],
    "Atlanta":      ["Buckhead", "Midtown", "Alpharetta", "West Midtown", "Perimeter"],
    "Charlotte":    ["SouthEnd", "Uptown", "Ballantyne", "University City"],
    "Nashville":    ["The Gulch", "Cool Springs", "Music Row", "Germantown"],
    "Phoenix":      ["Camelback Corridor", "Tempe", "Scottsdale", "Chandler"],
    "Tampa":        ["Westshore", "Downtown Tampa", "Brandon", "St. Petersburg"],
    "Austin":       ["Domain", "East Austin", "Southwest Austin", "CBD"],
    "Raleigh":      ["North Hills", "RTP", "Durham", "Cary"],
    "Philadelphia": ["Center City", "University City", "King of Prussia", "Navy Yard"],
    "Newark":       ["Harrison", "Jersey City", "Secaucus", "Newark CBD"],
}

STREET_NAMES = ["Commerce", "Peachtree", "Oak Ridge", "Market", "Meridian", "Harbor",
                "Innovation", "Legacy", "Cedar", "Riverside", "Congress", "Camelback",
                "Westshore", "Wade", "Broad", "Liberty", "Enterprise", "Summit",
                "Vantage", "Gateway", "Franklin", "Union", "Highland", "Parkway",
                "Bridgewater", "Northgate", "Sterling", "Copperfield"]
STREET_TYPES = ["Blvd", "Ave", "St", "Pkwy", "Dr", "Way", "Ln", "Rd"]

PROP_WORDS_A = ["Meridian", "Summit", "Legacy", "Vantage", "Gateway", "Cornerstone",
                "Highland", "Sterling", "Copper", "Beacon", "Northgate", "Crossroads",
                "Ironworks", "Watermark", "Parkside", "Everline", "Solstice", "Kestrel",
                "Ashford", "Halcyon", "Vireo", "Cadence", "Marlowe", "Rowan", "Birchwood",
                "Wexford", "Draper", "Foundry"]
PROP_WORDS_B = {
    "Office":      ["Tower", "Center", "Plaza", "Corporate Center", "One", "Place"],
    "Retail":      ["Marketplace", "Shops", "Town Center", "Crossing", "Commons", "Square"],
    "Industrial":  ["Logistics Center", "Distribution", "Industrial Park", "Flex Center", "Commerce Park"],
    "Multifamily": ["Residences", "Apartments", "Flats", "Lofts", "Living", "at the Domain"],
    "Mixed-Use":   ["District", "Yards", "Quarter", "Collective", "Row", "Union"],
}

INDUSTRIES = ["Technology", "Financial Services", "Healthcare", "Legal", "Insurance",
              "Consulting", "Logistics", "Manufacturing", "E-commerce", "Biotech",
              "Government", "Media", "Retail Apparel", "Food & Beverage", "Fitness",
              "Coworking", "Real Estate", "Energy", "Education", "Telecom"]

NATIONAL_TENANTS = ["Starbucks", "Chase Bank", "FedEx", "Chipotle", "AT&T Store",
                    "Regions Bank", "Panera Bread", "T-Mobile", "CVS Pharmacy",
                    "Orangetheory Fitness", "Verizon", "Sherwin-Williams"]
NATIONAL_INDUSTRY = {
    "Starbucks": "Food & Beverage", "Chase Bank": "Financial Services",
    "FedEx": "Logistics", "Chipotle": "Food & Beverage", "AT&T Store": "Telecom",
    "Regions Bank": "Financial Services", "Panera Bread": "Food & Beverage",
    "T-Mobile": "Telecom", "CVS Pharmacy": "Healthcare",
    "Orangetheory Fitness": "Fitness", "Verizon": "Telecom",
    "Sherwin-Williams": "Manufacturing",
}

TENANT_PREFIX = ["Apex", "Blue Ridge", "Catalyst", "Delta", "Evergreen", "Fortis",
                 "Granite", "Horizon", "Ironclad", "Juniper", "Keystone", "Lumen",
                 "Momentum", "Northstar", "Optima", "Pinnacle", "Quantum", "Redwood",
                 "Sentinel", "Titan", "Ubiquity", "Vertex", "Waypoint", "Zenith",
                 "Anchor", "Bright", "Copperline", "Dynamo", "Elmwood", "Foundry"]
TENANT_SUFFIX = {
    "Technology": ["Systems", "Labs", "Software", "Analytics", "AI", "Networks"],
    "Financial Services": ["Capital", "Advisors", "Partners", "Wealth", "Financial"],
    "Healthcare": ["Health", "Medical Group", "Care", "Clinics", "Diagnostics"],
    "Legal": ["Law Group", "& Associates", "Legal", "LLP", "Counsel"],
    "Insurance": ["Insurance", "Underwriters", "Risk", "Assurance"],
    "Consulting": ["Consulting", "Advisory", "Group", "Strategy"],
    "Logistics": ["Logistics", "Freight", "Supply Chain", "Distribution"],
    "Manufacturing": ["Manufacturing", "Industries", "Fabrication", "Works"],
    "E-commerce": ["Commerce", "Retail", "Direct", "Brands"],
    "Biotech": ["Biosciences", "Therapeutics", "Bio", "Genomics"],
    "Government": ["Agency", "Authority", "Bureau", "Services"],
    "Media": ["Media", "Studios", "Broadcasting", "Digital"],
    "Retail Apparel": ["Apparel", "Outfitters", "Style Co", "Threads"],
    "Food & Beverage": ["Foods", "Kitchen", "Beverage Co", "Provisions"],
    "Fitness": ["Fitness", "Wellness", "Athletics", "Studio"],
    "Coworking": ["Workspaces", "Cowork", "Collective", "Hub"],
    "Real Estate": ["Realty", "Properties", "Development", "Holdings"],
    "Energy": ["Energy", "Power", "Renewables", "Utilities"],
    "Education": ["Learning", "Academy", "Education", "Institute"],
    "Telecom": ["Communications", "Telecom", "Networks", "Wireless"],
}

FIRST_NAMES = ["James", "Maria", "David", "Sarah", "Michael", "Jennifer", "Robert",
               "Linda", "William", "Patricia", "Richard", "Elizabeth", "Thomas",
               "Susan", "Daniel", "Karen", "Anthony", "Nancy", "Kevin", "Lisa",
               "Brian", "Amanda", "Carlos", "Priya", "Wei", "Aisha", "Marcus", "Elena"]
LAST_NAMES = ["Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia", "Miller",
              "Davis", "Rodriguez", "Martinez", "Hernandez", "Lopez", "Gonzalez",
              "Wilson", "Anderson", "Patel", "Nguyen", "Kim", "Chen", "Okafor",
              "Reyes", "Cohen", "Murphy", "Bennett", "Foster", "Sullivan"]

BROKERS = ["Alan Whitfield", "Grace Delaney", "Marcus Trent", "Sofia Ramirez",
           "Derek Holloway", "Naomi Frost", "Vincent Cho", "Rebecca Sterling",
           "Paul Anders", "Diana Voss"]
BROKER_FIRMS = ["CBRE", "JLL", "Cushman & Wakefield", "Newmark", "Colliers",
                "Marcus & Millichap", "Eastdil Secured", "Berkadia"]

LENDERS = ["Wells Fargo", "JPMorgan Chase", "Fannie Mae", "Freddie Mac",
           "MetLife Investment Management", "Prudential", "Goldman Sachs Bank",
           "Deutsche Bank", "PNC Real Estate", "Ladder Capital", "Blackstone Mortgage",
           "Nuveen", "Regions Bank", "Truist"]

VENDOR_CATS = ["Landscaping", "HVAC", "Janitorial", "Security", "Elevator",
               "Plumbing", "Roofing", "Snow Removal", "Waste", "Fire & Life Safety"]
VENDOR_PREFIX = ["Premier", "Reliable", "Metro", "Sunbelt", "Allstate", "Cornerstone",
                 "ProTech", "Elite", "Guardian", "Summit", "Apex", "Frontline",
                 "Regional", "United", "Precision"]

CARRIERS = ["Travelers", "Chubb", "FM Global", "Zurich", "AIG", "Liberty Mutual",
            "The Hartford", "CNA"]

# ----------------------------------------------------------------------------
# 1. PROPERTIES
# ----------------------------------------------------------------------------
PTYPE_MIX = (["Office"] * 7 + ["Retail"] * 6 + ["Industrial"] * 6 +
             ["Multifamily"] * 6 + ["Mixed-Use"] * 3)
random.shuffle(PTYPE_MIX)
N_PROPS = len(PTYPE_MIX)  # 28

market_keys = list(MARKETS.keys())

properties = []
used_names = set()

# Story assets chosen up front:
DISTRESSED_PID = "PROP-0009"   # office, occupancy collapse
LEASEUP_PID = "PROP-0021"      # multifamily lease-up ramp
BIG_CAPEX_PID = "PROP-0004"    # big CapEx year (2023)
REFI_PID = "PROP-0015"         # refinance in 2023

for i in range(N_PROPS):
    pid = f"PROP-{i+1:04d}"
    ptype = PTYPE_MIX[i]
    market = market_keys[i % len(market_keys)]
    state, mlat, mlng = MARKETS[market]
    submarket = choice(SUBMARKETS[market])

    # unique property name
    while True:
        a = choice(PROP_WORDS_A)
        b = choice(PROP_WORDS_B[ptype])
        name = f"{a} {b}"
        if name not in used_names:
            used_names.add(name)
            break

    asset_class = str(rng.choice(["A", "B", "C"], p=[0.4, 0.45, 0.15]))
    year_built = int(rng.integers(1978, 2022))

    lat = round(mlat + float(rng.normal(0, 0.08)), 6)
    lng = round(mlng + float(rng.normal(0, 0.08)), 6)

    if ptype == "Multifamily":
        num_units = int(rng.integers(120, 360))
        rentable_sqft = num_units * int(rng.integers(820, 1060))
    elif ptype == "Office":
        num_units = int(rng.integers(8, 40))       # suites
        rentable_sqft = int(rng.integers(90000, 420000))
    elif ptype == "Retail":
        num_units = int(rng.integers(8, 32))
        rentable_sqft = int(rng.integers(45000, 210000))
    elif ptype == "Industrial":
        num_units = int(rng.integers(2, 12))
        rentable_sqft = int(rng.integers(120000, 650000))
    else:  # Mixed-Use
        num_units = int(rng.integers(40, 180))
        rentable_sqft = int(rng.integers(150000, 450000))

    # acquisition
    acq_offset_days = int(rng.integers(0, 365 * 4))  # acquired 2021-2024ish
    acquisition_date = START + timedelta(days=acq_offset_days)

    # price per sqft/unit by type
    if ptype == "Multifamily":
        ppu = rnd(140000, 280000)
        acquisition_price = round(ppu * num_units, -3)
    else:
        psf = {"Office": rnd(210, 420), "Retail": rnd(180, 340),
               "Industrial": rnd(85, 170), "Mixed-Use": rnd(230, 400)}[ptype]
        acquisition_price = round(psf * rentable_sqft, -3)

    going_in_cap = rnd(4.5, 7.8)

    # appreciation to current valuation (2025), distressed asset devalues
    yrs_held = (date(2025, 12, 31) - acquisition_date).days / 365.25
    appr = 1.0 + float(rng.normal(0.045, 0.02)) * yrs_held
    if pid == DISTRESSED_PID:
        appr = 0.72  # value impaired
    current_valuation = round(acquisition_price * max(appr, 0.55), -3)

    # occupancy (Dec 2025 snapshot) — set later from rent roll; seed a base here
    base_occ = {"Office": rnd(0.82, 0.95), "Retail": rnd(0.88, 0.98),
                "Industrial": rnd(0.90, 1.0), "Multifamily": rnd(0.90, 0.97),
                "Mixed-Use": rnd(0.86, 0.96)}[ptype]
    if pid == DISTRESSED_PID:
        base_occ = 0.58
    if pid == LEASEUP_PID:
        base_occ = 0.93  # ends stabilized after ramp

    sn = f"{int(rng.integers(100, 9999))} {choice(STREET_NAMES)} {choice(STREET_TYPES)}"
    zipc = f"{int(rng.integers(10000, 99999)):05d}"

    properties.append({
        "property_id": pid,
        "property_name": name,
        "property_type": ptype,
        "asset_class": asset_class,
        "address": sn,
        "city": market,
        "state": state,
        "zip": zipc,
        "latitude": lat,
        "longitude": lng,
        "year_built": year_built,
        "rentable_sqft": rentable_sqft,
        "num_units": num_units,
        "acquisition_date": acquisition_date.isoformat(),
        "acquisition_price": int(acquisition_price),
        "current_valuation": int(current_valuation),
        "going_in_cap_rate": going_in_cap,
        "current_occupancy_pct": round(base_occ * 100, 1),
        "market": market,
        "submarket": submarket,
    })

props_df = pd.DataFrame(properties)
prop_by_id = {p["property_id"]: p for p in properties}

# ----------------------------------------------------------------------------
# 4. TENANTS  (build before leases so leases reference them)
# ----------------------------------------------------------------------------
CREDIT = ["AAA", "AA", "A", "BBB", "BB", "B", "NR"]
CREDIT_P = [0.02, 0.05, 0.12, 0.20, 0.18, 0.13, 0.30]

tenants = []
tenant_names_used = set()


def make_tenant_name(industry):
    if rng.random() < 0.10:
        nt = choice(NATIONAL_TENANTS)
        return nt, NATIONAL_INDUSTRY[nt], True
    for _ in range(50):
        p = choice(TENANT_PREFIX)
        s = choice(TENANT_SUFFIX[industry])
        nm = f"{p} {s}".strip()
        if nm not in tenant_names_used:
            return nm, industry, False
    return f"{choice(TENANT_PREFIX)} {int(rng.integers(1,999))} {industry}", industry, False


# We will create tenants lazily as we build leases; pre-seed a pool though.
def new_tenant():
    industry = choice(INDUSTRIES)
    nm, ind, national = make_tenant_name(industry)
    tenant_names_used.add(nm)
    tid = f"TEN-{len(tenants)+1:04d}"
    credit = str(rng.choice(CREDIT, p=CREDIT_P))
    if national:
        credit = str(rng.choice(["AAA", "AA", "A", "BBB"], p=[0.2, 0.3, 0.3, 0.2]))
    hc_market = choice(list(MARKETS.keys()))
    fn, ln = choice(FIRST_NAMES), choice(LAST_NAMES)
    contact = f"{fn} {ln}"
    domain = nm.lower().replace(" ", "").replace("&", "and").replace(",", "")[:18]
    email = f"{fn[0].lower()}.{ln.lower()}@{domain}.com"
    rel_start = START + timedelta(days=int(rng.integers(-1500, 1000)))
    t = {
        "tenant_id": tid,
        "tenant_name": nm,
        "industry": ind,
        "credit_rating": credit,
        "headquartered_city": hc_market,
        "contact_name": contact,
        "contact_email": email,
        "is_national_credit": "Y" if (national or credit in ("AAA", "AA")) else "N",
        "relationship_start": rel_start.isoformat(),
    }
    tenants.append(t)
    return t


# ----------------------------------------------------------------------------
# 3. LEASES  (also defines the unit universe for rent roll)
# ----------------------------------------------------------------------------
# For each property we define units. Commercial: N suites. Multifamily: sample of units
# get individual "leases" but rent roll iterates all units.
leases = []
# unit registry: property_id -> list of dict(unit_id, sqft, is_residential)
units_by_prop = {}

LEASE_TYPE_BY_PTYPE = {
    "Office": ["NNN", "Gross", "Modified Gross"],
    "Retail": ["NNN", "Modified Gross"],
    "Industrial": ["NNN"],
    "Multifamily": ["Residential"],
    "Mixed-Use": ["NNN", "Modified Gross", "Residential"],
}

# base rent PSF annual ranges by type (NNN-equivalent)
def base_psf(ptype):
    if ptype == "Office":
        return rnd(25, 55)
    if ptype == "Retail":
        return rnd(18, 40)
    if ptype == "Industrial":
        return rnd(6, 14)
    if ptype == "Mixed-Use":
        return rnd(22, 46)
    return None  # multifamily handled per-unit as $/mo


def resid_rent_mo():
    return rnd(1400, 2600, 0)


for p in properties:
    pid = p["property_id"]
    ptype = p["property_type"]
    units_by_prop[pid] = []

    if ptype == "Multifamily" or (ptype == "Mixed-Use"):
        # residential units
        n_res = p["num_units"] if ptype == "Multifamily" else int(p["num_units"])
        avg_unit_sf = max(int(p["rentable_sqft"] / max(n_res, 1)), 600) if ptype == "Multifamily" else int(rng.integers(680, 1050))
        for u in range(n_res):
            usf = int(np.clip(rng.normal(avg_unit_sf, 90), 520, 1500))
            units_by_prop[pid].append({
                "unit_id": f"{pid}-U{u+1:03d}",
                "sqft": usf, "residential": True,
            })
        # mixed-use also has a few commercial suites at ground floor
        if ptype == "Mixed-Use":
            n_comm = int(rng.integers(4, 10))
            comm_sf_total = int(p["rentable_sqft"] * 0.18)
            for u in range(n_comm):
                usf = max(int(comm_sf_total / n_comm), 1200)
                units_by_prop[pid].append({
                    "unit_id": f"{pid}-C{u+1:03d}",
                    "sqft": usf, "residential": False,
                })
    else:
        # commercial suites summing ~ rentable_sqft
        n = p["num_units"]
        # distribute sqft with some large + small suites
        weights = rng.random(n) + 0.3
        weights = weights / weights.sum()
        for u in range(n):
            usf = max(int(p["rentable_sqft"] * weights[u]), 800)
            units_by_prop[pid].append({
                "unit_id": f"{pid}-S{u+1:03d}",
                "sqft": usf, "residential": False,
            })

# Now create leases per unit. Commercial units get long-term leases with an
# expiration ladder; residential units get 12-month leases (represented as the
# current active lease). Vacant units may have no active lease.

def make_commercial_lease(pid, unit, ptype):
    t = new_tenant()
    tid = t["tenant_id"]
    lt = choice(LEASE_TYPE_BY_PTYPE[ptype])
    lease_id = f"LSE-{len(leases)+1:05d}"
    sqft = unit["sqft"]
    psf = base_psf(ptype)
    term_months = int(rng.choice([36, 60, 84, 120, 60, 84], p=[0.15, 0.25, 0.2, 0.1, 0.15, 0.15]))
    # commencement spread across window so expirations ladder
    comm = START + timedelta(days=int(rng.integers(-900, 365 * 4 + 300)))
    exp = add_months(comm, term_months)
    esc = rnd(2.0, 4.0)
    free_rent = int(rng.choice([0, 0, 1, 2, 3], p=[0.4, 0.2, 0.2, 0.12, 0.08]))
    ti = round(psf * rng.uniform(0.4, 1.6), 2) if ptype != "Industrial" else round(rng.uniform(1, 6), 2)
    lc = rnd(3.0, 6.0)
    sec_dep = round(psf * sqft / 12 * rng.uniform(1, 3), 0)

    today = date(2025, 12, 1)
    if exp < today:
        status = str(rng.choice(["Expired", "Holdover"], p=[0.7, 0.3]))
    elif comm > today:
        status = "Pending"
    else:
        status = "Active"

    leases.append({
        "lease_id": lease_id,
        "property_id": pid,
        "unit_id": unit["unit_id"],
        "tenant_id": tid,
        "tenant_name": t["tenant_name"],
        "industry": t["industry"],
        "lease_type": lt,
        "leased_sqft": sqft,
        "commencement_date": comm.isoformat(),
        "expiration_date": exp.isoformat(),
        "term_months": term_months,
        "base_rent_psf_annual": psf,
        "annual_escalation_pct": esc,
        "free_rent_months": free_rent,
        "ti_allowance_psf": ti,
        "leasing_commission_pct": lc,
        "security_deposit": int(sec_dep),
        "renewal_option": str(rng.choice(["Y", "N"], p=[0.6, 0.4])),
        "status": status,
    })
    unit["_lease"] = leases[-1]
    unit["_tenant"] = t
    unit["_psf"] = psf
    return leases[-1]


def make_resid_lease(pid, unit):
    t = new_tenant()
    tid = t["tenant_id"]
    lease_id = f"LSE-{len(leases)+1:05d}"
    sqft = unit["sqft"]
    rent_mo = resid_rent_mo()
    term_months = 12
    comm = date(2025, 1, 1) + timedelta(days=int(rng.integers(-200, 200)))
    exp = add_months(comm, term_months)
    leases.append({
        "lease_id": lease_id,
        "property_id": pid,
        "unit_id": unit["unit_id"],
        "tenant_id": tid,
        "tenant_name": t["tenant_name"],
        "industry": "Residential",
        "lease_type": "Residential",
        "leased_sqft": sqft,
        "commencement_date": comm.isoformat(),
        "expiration_date": exp.isoformat(),
        "term_months": term_months,
        "base_rent_psf_annual": round(rent_mo * 12 / sqft, 2),
        "annual_escalation_pct": rnd(2.0, 5.0),
        "free_rent_months": int(rng.choice([0, 0, 0, 1], p=[0.7, 0.1, 0.1, 0.1])),
        "ti_allowance_psf": 0.0,
        "leasing_commission_pct": 0.0,
        "security_deposit": int(rent_mo),
        "renewal_option": "Y",
        "status": "Active",
    })
    unit["_lease"] = leases[-1]
    unit["_tenant"] = t
    unit["_rent_mo"] = rent_mo
    return leases[-1]


for p in properties:
    pid = p["property_id"]
    ptype = p["property_type"]
    occ_target = p["current_occupancy_pct"] / 100.0
    for unit in units_by_prop[pid]:
        # decide if unit is currently leased (occupancy target). Vacancy => no active lease
        occupied = rng.random() < occ_target
        unit["_occupied_now"] = occupied
        if unit["residential"]:
            if occupied:
                make_resid_lease(pid, unit)
        else:
            if occupied or rng.random() < 0.6:
                # even some "vacant now" units had a prior (expired) lease
                make_commercial_lease(pid, unit, ptype)

leases_df = pd.DataFrame(leases)

# ----------------------------------------------------------------------------
# 2. RENT ROLL  (monthly line per unit, 5 years)  — the big table
# ----------------------------------------------------------------------------
# Problem/delinquent tenants
problem_tenant_ids = set()
if len(tenants) > 5:
    problem_tenant_ids = set(t["tenant_id"] for t in
                             rng.choice(tenants, size=6, replace=False).tolist())
problem_tenant_ids = set(list(problem_tenant_ids)[:6])
# make one specific chronic delinquent
CHRONIC_DELINQUENT = tenants[7]["tenant_id"] if len(tenants) > 7 else None
if CHRONIC_DELINQUENT:
    problem_tenant_ids.add(CHRONIC_DELINQUENT)


def seasonal_occ_factor(pid, d):
    """Occupancy trajectory over time for story assets, else near-stable."""
    mi = month_index(d)
    if pid == DISTRESSED_PID:
        # office starts ok ~2021, collapses through 2023, partial recovery
        if d.year <= 2021:
            return 0.90
        if d.year == 2022:
            return 0.90 - (d.month / 12) * 0.15
        if d.year == 2023:
            return 0.75 - (d.month / 12) * 0.20
        return 0.55 + min((mi - month_index(date(2024, 1, 1))) * 0.004, 0.06)
    if pid == LEASEUP_PID:
        # multifamily delivered 2022, ramps from 0.35 -> 0.93
        if d.year <= 2021:
            return 0.0  # not yet in service / pre-stabilization
        if d.year == 2022:
            return min(0.30 + (d.month - 1) * 0.05, 0.75)
        if d.year == 2023:
            return min(0.75 + (d.month - 1) * 0.02, 0.93)
        return 0.93
    return None


rr_rows = []
for p in properties:
    pid = p["property_id"]
    ptype = p["property_type"]
    base_occ = p["current_occupancy_pct"] / 100.0
    units = units_by_prop[pid]
    for d in MONTHS:
        dstr = d.strftime("%Y-%m-01")
        traj = seasonal_occ_factor(pid, d)
        month_occ = traj if traj is not None else base_occ
        # small monthly noise
        month_occ = float(np.clip(month_occ + rng.normal(0, 0.015), 0, 1))
        for unit in units:
            lease = unit.get("_lease")
            usf = unit["sqft"]
            # per-unit occupancy this month
            occ = rng.random() < month_occ
            if traj is not None and traj == 0.0:
                occ = False  # lease-up not delivered yet

            if unit["residential"]:
                rent_mo = unit.get("_rent_mo", resid_rent_mo())
                base_rent = round(rent_mo, 2) if occ else 0.0
                cam = 0.0
                other = round(base_rent * rng.uniform(0.03, 0.08), 2) if occ else 0.0
            else:
                psf = unit.get("_psf", base_psf(ptype) or 20)
                monthly_psf = psf / 12
                base_rent = round(monthly_psf * usf, 2) if occ else 0.0
                # CAM reimbursement for NNN
                lt = lease["lease_type"] if lease else "NNN"
                cam_rate = {"NNN": rng.uniform(4, 9), "Modified Gross": rng.uniform(1, 3),
                            "Gross": 0.0}.get(lt, rng.uniform(3, 7))
                cam = round(cam_rate / 12 * usf, 2) if occ else 0.0
                other = round(base_rent * rng.uniform(0.0, 0.03), 2) if occ else 0.0

            scheduled_total = round(base_rent + cam + other, 2)

            # collections
            tid = unit.get("_tenant", {}).get("tenant_id") if unit.get("_tenant") else None
            delinq = 0.0
            if occ and scheduled_total > 0:
                if tid in problem_tenant_ids and rng.random() < 0.35:
                    collect_rate = rng.uniform(0.0, 0.7)
                elif tid == CHRONIC_DELINQUENT:
                    collect_rate = rng.uniform(0.2, 0.85)
                elif rng.random() < 0.02:
                    collect_rate = rng.uniform(0.5, 0.95)
                else:
                    collect_rate = rng.uniform(0.985, 1.0)
                amount_collected = round(scheduled_total * collect_rate, 2)
                delinq = round(scheduled_total - amount_collected, 2)
            else:
                amount_collected = 0.0

            status = "Occupied" if occ else "Vacant"
            # a few "Notice" statuses in the month before a residential lease turns
            if occ and unit["residential"] and rng.random() < 0.01:
                status = "Notice"

            rr_rows.append((
                dstr, pid, unit["unit_id"],
                tid if occ else "",
                lease["lease_id"] if (lease and occ) else "",
                usf, base_rent, cam, other, scheduled_total,
                amount_collected, delinq, status,
            ))

rent_roll_df = pd.DataFrame(rr_rows, columns=[
    "month", "property_id", "unit_id", "tenant_id", "lease_id", "suite_sqft",
    "base_rent_scheduled", "cam_reimbursement", "other_income", "scheduled_total",
    "amount_collected", "delinquency_amount", "occupancy_status",
])

# ----------------------------------------------------------------------------
# 5. TRANSACTIONS
# ----------------------------------------------------------------------------
transactions = []
tx_i = 0

# every property has an acquisition record
for p in properties:
    tx_i += 1
    pid = p["property_id"]
    ptype = p["property_type"]
    price = p["acquisition_price"]
    if ptype == "Multifamily":
        denom = p["num_units"]; pps = round(price / denom, 0)
    else:
        denom = p["rentable_sqft"]; pps = round(price / denom, 2)
    debt = round(price * rng.uniform(0.55, 0.70), -3)
    transactions.append({
        "transaction_id": f"TX-{tx_i:04d}",
        "property_id": pid,
        "type": "Acquisition",
        "close_date": p["acquisition_date"],
        "price": int(price),
        "cap_rate": p["going_in_cap_rate"],
        "price_per_sqft_or_unit": pps,
        "buyer": "Meridian Property Group",
        "seller": f"{choice(TENANT_PREFIX)} {choice(['Holdings','Realty','Capital','Partners'])}",
        "broker": choice(BROKERS),
        "broker_firm": choice(BROKER_FIRMS),
        "debt_amount": int(debt),
        "equity_amount": int(price - debt),
    })

# ~8 dispositions (sell some, incl. the distressed asset at a loss later)
dispo_props = rng.choice([p["property_id"] for p in properties], size=8, replace=False).tolist()
if DISTRESSED_PID not in dispo_props:
    dispo_props[0] = DISTRESSED_PID
for pid in dispo_props:
    p = prop_by_id[pid]
    tx_i += 1
    close = date(2024, 1, 1) + timedelta(days=int(rng.integers(0, 700)))
    if pid == DISTRESSED_PID:
        price = int(p["current_valuation"] * rng.uniform(0.9, 1.02))  # sold at impaired value
        cap = rnd(8.0, 9.5)
    else:
        price = int(p["current_valuation"] * rng.uniform(1.0, 1.12))
        cap = rnd(4.5, 6.5)
    if p["property_type"] == "Multifamily":
        pps = round(price / p["num_units"], 0)
    else:
        pps = round(price / p["rentable_sqft"], 2)
    transactions.append({
        "transaction_id": f"TX-{tx_i:04d}",
        "property_id": pid,
        "type": "Disposition",
        "close_date": close.isoformat(),
        "price": price,
        "cap_rate": cap,
        "price_per_sqft_or_unit": pps,
        "buyer": f"{choice(TENANT_PREFIX)} {choice(['REIT','Capital','Group','Investors'])}",
        "seller": "Meridian Property Group",
        "broker": choice(BROKERS),
        "broker_firm": choice(BROKER_FIRMS),
        "debt_amount": 0,
        "equity_amount": price,
    })

# refinance transaction for REFI_PID
p = prop_by_id[REFI_PID]
tx_i += 1
refi_amt = round(p["current_valuation"] * rng.uniform(0.6, 0.68), -3)
transactions.append({
    "transaction_id": f"TX-{tx_i:04d}",
    "property_id": REFI_PID,
    "type": "Refinance",
    "close_date": date(2023, 6, 15).isoformat(),
    "price": int(refi_amt),
    "cap_rate": p["going_in_cap_rate"],
    "price_per_sqft_or_unit": round(refi_amt / p["rentable_sqft"], 2),
    "buyer": "Meridian Property Group",
    "seller": "Meridian Property Group",
    "broker": choice(BROKERS),
    "broker_firm": "Eastdil Secured",
    "debt_amount": int(refi_amt),
    "equity_amount": 0,
})

transactions_df = pd.DataFrame(transactions)

# ----------------------------------------------------------------------------
# 6. LOANS
# ----------------------------------------------------------------------------
loans = []
loan_i = 0
LOAN_TYPES = {
    "Multifamily": ["Agency", "Agency", "Bank", "Life Co"],
    "Office": ["CMBS", "Bank", "Life Co"],
    "Retail": ["CMBS", "Bank", "Life Co"],
    "Industrial": ["Life Co", "Bank", "CMBS"],
    "Mixed-Use": ["Bank", "CMBS", "Bridge"],
}
disposed = set(t["property_id"] for t in transactions if t["type"] == "Disposition")

for p in properties:
    pid = p["property_id"]
    if pid in disposed and pid != REFI_PID:
        # loan paid off at sale — still record it as originated then note current bal 0
        pass
    loan_i += 1
    ptype = p["property_type"]
    ltype = choice(LOAN_TYPES[ptype])
    orig = date.fromisoformat(p["acquisition_date"]) + timedelta(days=int(rng.integers(-5, 25)))
    term_yrs = int(rng.choice([5, 7, 10, 10, 7], p=[0.2, 0.25, 0.35, 0.1, 0.1]))
    maturity = date(orig.year + term_yrs, orig.month, min(orig.day, 28))
    ltv = rnd(55, 70, 1)
    orig_bal = round(p["acquisition_price"] * ltv / 100, -3)
    rate_type = "Floating" if ltype in ("Bridge", "Bank") and rng.random() < 0.5 else "Fixed"
    if rate_type == "Fixed":
        rate = rnd(3.4, 6.8)
        index = "Fixed"
        spread = 0
    else:
        spread = int(rng.integers(160, 380))
        rate = round(4.3 + spread / 100, 3)  # SOFR ~4.3 assumed
        index = "SOFR"
    io_period = int(rng.choice([0, 12, 24, 36, 60], p=[0.35, 0.15, 0.2, 0.2, 0.1]))
    amort_yrs = int(rng.choice([25, 30, 30, 0], p=[0.25, 0.4, 0.25, 0.1]))
    amort = "Interest Only" if amort_yrs == 0 else f"{amort_yrs}-yr"

    # current balance: amortize a bit
    months_elapsed = max((date(2025, 12, 31) - orig).days // 30, 0)
    if amort_yrs == 0 or months_elapsed <= io_period:
        cur_bal = orig_bal
    else:
        amort_months = months_elapsed - io_period
        # rough straight-line paydown proxy
        paydown = orig_bal * (amort_months / (amort_yrs * 12)) * 0.55
        cur_bal = max(round(orig_bal - paydown, -3), orig_bal * 0.7)
    if pid in disposed and pid != REFI_PID:
        cur_bal = 0

    dscr = rnd(1.10, 1.90)
    if pid == DISTRESSED_PID:
        dscr = rnd(0.85, 1.05)

    loans.append({
        "loan_id": f"LOAN-{loan_i:04d}",
        "property_id": pid,
        "lender": choice(LENDERS),
        "loan_type": ltype,
        "origination_date": orig.isoformat(),
        "maturity_date": maturity.isoformat(),
        "original_balance": int(orig_bal),
        "current_balance": int(cur_bal),
        "interest_rate": rate,
        "rate_type": rate_type,
        "amortization": amort,
        "io_period_months": io_period,
        "ltv_at_origination": ltv,
        "current_dscr": dscr,
        "spread_bps": spread,
        "index": index,
    })

# add the refinance loan (supersedes) for REFI_PID
loan_i += 1
p = prop_by_id[REFI_PID]
refi_bal = round(p["current_valuation"] * 0.64, -3)
loans.append({
    "loan_id": f"LOAN-{loan_i:04d}",
    "property_id": REFI_PID,
    "lender": "MetLife Investment Management",
    "loan_type": "Life Co",
    "origination_date": date(2023, 6, 15).isoformat(),
    "maturity_date": date(2033, 6, 15).isoformat(),
    "original_balance": int(refi_bal),
    "current_balance": int(refi_bal * 0.97),
    "interest_rate": 5.35,
    "rate_type": "Fixed",
    "amortization": "30-yr",
    "io_period_months": 36,
    "ltv_at_origination": 64.0,
    "current_dscr": rnd(1.35, 1.65),
    "spread_bps": 0,
    "index": "Fixed",
})
loans_df = pd.DataFrame(loans)

# ----------------------------------------------------------------------------
# 7. OPERATING STATEMENT  (property x month)  — hero financial table
# ----------------------------------------------------------------------------
# expense ratios (share of EGI) by type
OPEX_PROFILE = {
    "Office":      dict(tax=0.11, ins=0.02, util=0.06, rm=0.05, mgmt=0.03, pay=0.05, mkt=0.01, ga=0.02),
    "Retail":      dict(tax=0.10, ins=0.02, util=0.03, rm=0.04, mgmt=0.03, pay=0.03, mkt=0.02, ga=0.02),
    "Industrial":  dict(tax=0.09, ins=0.015, util=0.02, rm=0.03, mgmt=0.025, pay=0.02, mkt=0.005, ga=0.015),
    "Multifamily": dict(tax=0.12, ins=0.03, util=0.05, rm=0.07, mgmt=0.04, pay=0.09, mkt=0.02, ga=0.03),
    "Mixed-Use":   dict(tax=0.11, ins=0.025, util=0.05, rm=0.05, mgmt=0.035, pay=0.06, mkt=0.02, ga=0.025),
}

# Precompute per-property-month scheduled + collected from rent roll
rr_grp = rent_roll_df.groupby(["property_id", "month"]).agg(
    gpr=("scheduled_total", "sum"),
    base=("base_rent_scheduled", "sum"),
    collected=("amount_collected", "sum"),
    delinq=("delinquency_amount", "sum"),
    occ_units=("occupancy_status", lambda s: (s == "Occupied").sum()),
    tot_units=("occupancy_status", "size"),
).reset_index()
rr_lookup = {(r.property_id, r.month): r for r in rr_grp.itertuples(index=False)}

# capex big year mapping (built later too but need monthly capex here)
def capex_for(pid, d):
    """Baseline recurring capex + big-year spike for BIG_CAPEX_PID."""
    base_annual_psf = 0.4
    p = prop_by_id[pid]
    if p["property_type"] == "Multifamily":
        monthly = p["num_units"] * rng.uniform(30, 90)
    else:
        monthly = p["rentable_sqft"] * base_annual_psf / 12 * rng.uniform(0.5, 1.5)
    if pid == BIG_CAPEX_PID and d.year == 2023:
        monthly += p["rentable_sqft"] * rng.uniform(4, 9) / 12  # big lobby+HVAC+facade year
    return round(monthly, 2)


# debt service per property per month
def monthly_debt_service(pid, d):
    ploans = [l for l in loans if l["property_id"] == pid]
    if not ploans:
        return 0.0
    # use active loan by date
    active = None
    for l in ploans:
        od = date.fromisoformat(l["origination_date"])
        md = date.fromisoformat(l["maturity_date"])
        if od <= d <= md and l["current_balance"] >= 0:
            active = l
    if active is None:
        active = ploans[-1]
    if pid in disposed and pid != REFI_PID:
        # after disposition, no debt service
        dispo = [t for t in transactions if t["property_id"] == pid and t["type"] == "Disposition"]
        if dispo and d >= date.fromisoformat(dispo[0]["close_date"]):
            return 0.0
    bal = active["original_balance"]
    rate = active["interest_rate"] / 100
    return round(bal * rate / 12 + (0 if "Interest Only" in active["amortization"] else bal * 0.0016), 2)


os_rows = []
for p in properties:
    pid = p["property_id"]
    ptype = p["property_type"]
    prof = OPEX_PROFILE[ptype]
    # in-service check for lease-up asset
    for d in MONTHS:
        dstr = d.strftime("%Y-%m-01")
        rr = rr_lookup.get((pid, dstr))
        if rr is None:
            continue
        gpr = float(rr.gpr) if rr.gpr else 0.0
        # gross potential = base at full occupancy proxy; approximate from scheduled + vacancy
        occ_ratio = rr.occ_units / rr.tot_units if rr.tot_units else 0
        # gross potential rent = what it WOULD be at 100%
        gross_potential = round(gpr / occ_ratio, 2) if occ_ratio > 0.05 else round(gpr, 2)
        if pid == LEASEUP_PID and d.year <= 2021:
            # not yet in service
            gross_potential = 0.0
        vacancy_loss = round(gross_potential - gpr, 2)
        concessions = round(gpr * rng.uniform(0.0, 0.03), 2)
        egi = round(gpr - concessions, 2)
        if egi <= 0:
            egi = 0.0

        taxes = round(egi * prof["tax"] * rng.uniform(0.9, 1.1), 2)
        ins = round(egi * prof["ins"] * rng.uniform(0.9, 1.1), 2)
        util = round(egi * prof["util"] * rng.uniform(0.85, 1.2), 2)
        rm = round(egi * prof["rm"] * rng.uniform(0.8, 1.3), 2)
        mgmt = round(egi * prof["mgmt"], 2)
        payroll = round(egi * prof["pay"] * rng.uniform(0.9, 1.1), 2)
        mkt = round(egi * prof["mkt"] * rng.uniform(0.8, 1.4), 2)
        ga = round(egi * prof["ga"] * rng.uniform(0.9, 1.1), 2)
        # lease-up asset burns extra marketing during ramp
        if pid == LEASEUP_PID and d.year in (2022, 2023):
            mkt = round(mkt * 2.4, 2)
        total_opex = round(taxes + ins + util + rm + mgmt + payroll + mkt + ga, 2)
        noi = round(egi - total_opex, 2)
        cx = capex_for(pid, d)
        ds = monthly_debt_service(pid, d)
        cfad = round(noi - cx - ds, 2)

        os_rows.append((
            dstr, pid, gross_potential, vacancy_loss, concessions, egi,
            taxes, ins, util, rm, mgmt, payroll, mkt, ga, total_opex,
            noi, cx, ds, cfad,
        ))

operating_df = pd.DataFrame(os_rows, columns=[
    "month", "property_id", "gross_potential_rent", "vacancy_loss", "concessions",
    "effective_gross_income", "property_taxes", "insurance", "utilities",
    "repairs_maintenance", "management_fee", "payroll", "marketing", "general_admin",
    "total_opex", "net_operating_income", "capex", "debt_service", "cash_flow_after_debt",
])

# ----------------------------------------------------------------------------
# 8. CAPEX PROJECTS
# ----------------------------------------------------------------------------
CAPEX_CATS = {
    "Roof": "Full roof replacement / recoat",
    "HVAC": "Rooftop unit / chiller replacement",
    "Parking": "Lot resurface, restripe, LED lighting",
    "Lobby Renovation": "Lobby modernization and finishes",
    "Unit Turns": "Interior renovation, unit turns package",
    "Elevator": "Elevator modernization",
    "Facade": "Facade repair and repaint / EIFS",
}
capex_projects = []
cp_i = 0
for p in properties:
    pid = p["property_id"]
    n_proj = int(rng.integers(1, 4))
    if pid == BIG_CAPEX_PID:
        n_proj = 5
    for _ in range(n_proj):
        cp_i += 1
        cat = choice(list(CAPEX_CATS.keys()))
        if pid == BIG_CAPEX_PID:
            start = date(2023, int(rng.integers(1, 9)), int(rng.integers(1, 28)))
            budget = round(p["rentable_sqft"] * rng.uniform(3, 12), -3)
        else:
            start = START + timedelta(days=int(rng.integers(0, 365 * 5)))
            if p["property_type"] == "Multifamily":
                budget = round(rng.uniform(50000, 900000), -3)
            else:
                budget = round(p["rentable_sqft"] * rng.uniform(0.5, 4.5), -3)
        dur = int(rng.integers(30, 260))
        completion = start + timedelta(days=dur)
        if completion > date(2025, 12, 31):
            status = str(rng.choice(["In Progress", "Planned"], p=[0.7, 0.3]))
            actual = round(budget * rng.uniform(0.2, 0.7), -2) if status == "In Progress" else 0
            comp_str = ""
        else:
            status = "Complete"
            actual = round(budget * rng.uniform(0.88, 1.18), -2)
            comp_str = completion.isoformat()
        capex_projects.append({
            "project_id": f"CX-{cp_i:04d}",
            "property_id": pid,
            "category": cat,
            "description": CAPEX_CATS[cat],
            "start_date": start.isoformat(),
            "completion_date": comp_str,
            "budget": int(budget),
            "actual_cost": int(actual),
            "status": status,
        })
capex_df = pd.DataFrame(capex_projects)

# ----------------------------------------------------------------------------
# 9. VENDORS
# ----------------------------------------------------------------------------
vendors = []
v_i = 0
for cat in VENDOR_CATS:
    n = int(rng.integers(3, 6))
    for _ in range(n):
        v_i += 1
        mkt = choice(list(MARKETS.keys()))
        acv = round(rng.uniform(15000, 240000), -2)
        cstart = START + timedelta(days=int(rng.integers(-400, 900)))
        cend = cstart + timedelta(days=int(rng.choice([365, 730, 1095])))
        vendors.append({
            "vendor_id": f"VEN-{v_i:04d}",
            "vendor_name": f"{choice(VENDOR_PREFIX)} {cat.split(' ')[0]} {choice(['Services','Co','Group','LLC','Solutions'])}",
            "service_category": cat,
            "primary_market": mkt,
            "annual_contract_value": int(acv),
            "contract_start": cstart.isoformat(),
            "contract_end": cend.isoformat(),
            "rating": round(rng.uniform(3.2, 5.0), 1),
            "is_preferred": str(rng.choice(["Y", "N"], p=[0.35, 0.65])),
        })
vendors_df = pd.DataFrame(vendors)
vendors_by_cat = {}
for v in vendors:
    vendors_by_cat.setdefault(v["service_category"], []).append(v["vendor_id"])

# ----------------------------------------------------------------------------
# 10. WORK ORDERS  (thousands, seasonal)
# ----------------------------------------------------------------------------
WO_CATS = ["HVAC", "Plumbing", "Electrical", "Landscaping", "Janitorial",
           "Elevator", "Roofing", "Snow Removal", "Fire & Life Safety",
           "General Maintenance", "Pest Control", "Appliance"]
WO_VENDOR_MAP = {  # map WO category to a vendor service_category if present
    "HVAC": "HVAC", "Plumbing": "Plumbing", "Landscaping": "Landscaping",
    "Janitorial": "Janitorial", "Elevator": "Elevator", "Roofing": "Roofing",
    "Snow Removal": "Snow Removal", "Fire & Life Safety": "Fire & Life Safety",
    "Security": "Security",
}
PRIORITY = ["Emergency", "High", "Normal", "Low"]

wo_rows = []
wo_i = 0
for p in properties:
    pid = p["property_id"]
    ptype = p["property_type"]
    units = units_by_prop[pid]
    # baseline monthly WO volume scaled by size
    size_factor = (p["num_units"] if ptype in ("Multifamily", "Mixed-Use")
                   else p["rentable_sqft"] / 20000)
    for d in MONTHS:
        month = d.month
        # seasonality
        hvac_boost = 1.9 if month in (6, 7, 8) else (1.3 if month in (5, 9) else 1.0)
        winter_boost = 1.0
        base_count = max(int(size_factor * rng.uniform(0.10, 0.30)), 1)
        for _ in range(base_count):
            wo_i += 1
            # category weighting w/ season
            r = rng.random()
            if month in (12, 1, 2) and r < 0.18:
                cat = "Snow Removal" if p["state"] in ("PA", "NJ", "NC", "TN") else "HVAC"
            elif month in (6, 7, 8) and r < 0.42:
                cat = "HVAC"
            else:
                cat = choice(WO_CATS)
            prio = str(rng.choice(PRIORITY, p=[0.06, 0.18, 0.55, 0.21]))
            day = int(rng.integers(1, 28))
            opened = date(d.year, d.month, day)
            # SLA hours by priority
            sla = {"Emergency": 4, "High": 24, "Normal": 72, "Low": 168}[prio]
            # resolution time — sometimes breaches SLA
            base_res = sla * rng.uniform(0.3, 1.4)
            if cat == "HVAC" and month in (6, 7, 8):
                base_res *= rng.uniform(1.1, 1.8)  # summer HVAC backlog
            res_hours = round(base_res, 1)
            closed = datetime(opened.year, opened.month, opened.day) + timedelta(hours=res_hours)
            # some still open (recent months)
            still_open = (d >= date(2025, 11, 1) and rng.random() < 0.25)
            status = "Open" if still_open else "Closed"
            cost = 0.0
            if not still_open:
                cost = round({
                    "HVAC": rng.uniform(180, 4500), "Plumbing": rng.uniform(120, 2200),
                    "Electrical": rng.uniform(120, 1800), "Elevator": rng.uniform(300, 9000),
                    "Roofing": rng.uniform(400, 12000), "Snow Removal": rng.uniform(200, 3000),
                    "Fire & Life Safety": rng.uniform(150, 2500),
                }.get(cat, rng.uniform(60, 900)), 2)
            vcat = WO_VENDOR_MAP.get(cat)
            vid = choice(vendors_by_cat[vcat]) if vcat and vcat in vendors_by_cat else ""
            unit = choice(units)
            wo_rows.append((
                f"WO-{wo_i:06d}", pid, unit["unit_id"], vid, cat, prio,
                opened.isoformat(),
                (closed.date().isoformat() if not still_open else ""),
                status, cost,
                str(rng.choice(["Y", "N"], p=[0.55, 0.45])),
                sla,
                (res_hours if not still_open else ""),
            ))

work_orders_df = pd.DataFrame(wo_rows, columns=[
    "work_order_id", "property_id", "unit_id", "vendor_id", "category", "priority",
    "opened_date", "closed_date", "status", "cost", "tenant_reported",
    "sla_hours", "resolution_hours",
])

# ----------------------------------------------------------------------------
# 11. PROPERTY TAXES  (property x year)
# ----------------------------------------------------------------------------
JURIS = {
    "TX": "County Appraisal District", "GA": "County Tax Commissioner",
    "NC": "County Tax Office", "TN": "County Assessor", "AZ": "County Assessor",
    "FL": "County Property Appraiser", "PA": "County Board of Assessment",
    "NJ": "Municipal Tax Assessor",
}
ptax_rows = []
for p in properties:
    pid = p["property_id"]
    base_assessed = p["acquisition_price"] * rng.uniform(0.7, 0.95)
    for yr in range(2021, 2026):
        assessed = round(base_assessed * (1 + 0.04 * (yr - 2021)) * rng.uniform(0.97, 1.05), -3)
        if pid == DISTRESSED_PID and yr >= 2024:
            assessed = round(assessed * 0.75, -3)
        millage = round(rng.uniform(1.4, 2.9), 3)  # per $100 assessed
        gross_tax = round(assessed * millage / 100, 2)
        appeal = rng.random() < 0.22
        abatement = round(gross_tax * rng.uniform(0.05, 0.25), 2) if appeal else 0.0
        net = round(gross_tax - abatement, 2)
        ptax_rows.append({
            "property_id": pid,
            "tax_year": yr,
            "assessed_value": int(assessed),
            "millage_rate": millage,
            "gross_tax": gross_tax,
            "appeal_filed": "Y" if appeal else "N",
            "abatement_amount": abatement,
            "net_tax_paid": net,
            "taxing_jurisdiction": f"{p['city']} {JURIS.get(p['state'],'Tax Office')}",
        })
property_taxes_df = pd.DataFrame(ptax_rows)

# ----------------------------------------------------------------------------
# 12. INSURANCE POLICIES
# ----------------------------------------------------------------------------
ins_rows = []
ins_i = 0
# portfolio-level umbrella + terror
for cov in ["Umbrella", "Terror"]:
    ins_i += 1
    start = date(2025, 1, 1)
    ins_rows.append({
        "policy_id": f"POL-{ins_i:04d}",
        "property_id": "PORTFOLIO",
        "carrier": choice(CARRIERS),
        "coverage_type": cov,
        "policy_period_start": start.isoformat(),
        "policy_period_end": date(2025, 12, 31).isoformat(),
        "insured_value": int(sum(p["current_valuation"] for p in properties)),
        "annual_premium": int(round(rng.uniform(180000, 650000), -2)),
        "deductible": int(rng.choice([100000, 250000, 500000])),
        "claims_in_period": int(rng.integers(0, 3)),
    })
# per-property property + GL (+ flood for FL/coastal)
for p in properties:
    pid = p["property_id"]
    for cov in ["Property", "GL"]:
        ins_i += 1
        iv = int(p["current_valuation"] * rng.uniform(0.9, 1.15)) if cov == "Property" else int(p["current_valuation"])
        prem = iv * (rng.uniform(0.0025, 0.006) if cov == "Property" else rng.uniform(0.0004, 0.0011))
        ins_rows.append({
            "policy_id": f"POL-{ins_i:04d}",
            "property_id": pid,
            "carrier": choice(CARRIERS),
            "coverage_type": cov,
            "policy_period_start": date(2025, 1, 1).isoformat(),
            "policy_period_end": date(2025, 12, 31).isoformat(),
            "insured_value": iv,
            "annual_premium": int(round(prem, -2)),
            "deductible": int(rng.choice([10000, 25000, 50000, 100000])),
            "claims_in_period": int(rng.choice([0, 0, 0, 1, 2], p=[0.55, 0.2, 0.1, 0.1, 0.05])),
        })
    if p["state"] == "FL":
        ins_i += 1
        ins_rows.append({
            "policy_id": f"POL-{ins_i:04d}",
            "property_id": pid,
            "carrier": choice(CARRIERS),
            "coverage_type": "Flood",
            "policy_period_start": date(2025, 1, 1).isoformat(),
            "policy_period_end": date(2025, 12, 31).isoformat(),
            "insured_value": int(p["current_valuation"] * 0.6),
            "annual_premium": int(round(rng.uniform(45000, 180000), -2)),
            "deductible": int(rng.choice([50000, 100000])),
            "claims_in_period": int(rng.choice([0, 1], p=[0.7, 0.3])),
        })
insurance_df = pd.DataFrame(ins_rows)

# ----------------------------------------------------------------------------
# 13. MARKET COMPS
# ----------------------------------------------------------------------------
comps = []
c_i = 0
all_submarkets = [(mk, sm) for mk, sms in SUBMARKETS.items() for sm in sms]
for _ in range(62):
    c_i += 1
    mk, sm = choice(all_submarkets)
    ptype = choice(["Office", "Retail", "Industrial", "Multifamily", "Mixed-Use"])
    comp_type = str(rng.choice(["Sale", "Lease"], p=[0.5, 0.5]))
    d = START + timedelta(days=int(rng.integers(0, 365 * 5)))
    if comp_type == "Sale":
        if ptype == "Multifamily":
            price = round(rng.uniform(140000, 300000), -3)  # per unit
        else:
            price = round({"Office": rng.uniform(200, 440), "Retail": rng.uniform(170, 360),
                           "Industrial": rng.uniform(80, 180), "Mixed-Use": rng.uniform(220, 420)}[ptype], 2)
        cap = round(rng.uniform(4.4, 8.2), 2)
        party = f"{choice(TENANT_PREFIX)} {choice(['Capital','REIT','Partners','Group'])}"
        notes = f"{ptype} {comp_type.lower()} comp, {sm}"
    else:
        if ptype == "Multifamily":
            price = round(rng.uniform(1400, 2700), 0)  # per unit/mo
        else:
            price = round({"Office": rng.uniform(24, 56), "Retail": rng.uniform(18, 42),
                           "Industrial": rng.uniform(6, 15), "Mixed-Use": rng.uniform(22, 48)}[ptype], 2)
        cap = ""
        party = f"{choice(TENANT_PREFIX)} {choice(TENANT_SUFFIX[choice(INDUSTRIES)])}"
        notes = f"New {ptype.lower()} lease, {sm}"
    comps.append({
        "comp_id": f"COMP-{c_i:04d}",
        "submarket": f"{mk} - {sm}",
        "property_type": ptype,
        "comp_type": comp_type,
        "date": d.isoformat(),
        "price_or_rent_psf": price,
        "cap_rate": cap,
        "buyer_or_tenant": party,
        "notes": notes,
    })
comps_df = pd.DataFrame(comps)

# ----------------------------------------------------------------------------
# Update property current_occupancy_pct from Dec-2025 rent roll (integrity)
# ----------------------------------------------------------------------------
dec = rent_roll_df[rent_roll_df["month"] == "2025-12-01"]
occ_by_prop = dec.groupby("property_id")["occupancy_status"].apply(
    lambda s: round((s == "Occupied").mean() * 100, 1))
props_df["current_occupancy_pct"] = props_df["property_id"].map(occ_by_prop).fillna(
    props_df["current_occupancy_pct"])

tenants_df = pd.DataFrame(tenants)

# ----------------------------------------------------------------------------
# WRITE CSVs
# ----------------------------------------------------------------------------
outputs = {
    "properties.csv": props_df,
    "rent_roll.csv": rent_roll_df,
    "leases.csv": leases_df,
    "tenants.csv": tenants_df,
    "transactions.csv": transactions_df,
    "loans.csv": loans_df,
    "operating_statement.csv": operating_df,
    "capex_projects.csv": capex_df,
    "vendors.csv": vendors_df,
    "work_orders.csv": work_orders_df,
    "property_taxes.csv": property_taxes_df,
    "insurance_policies.csv": insurance_df,
    "market_comps.csv": comps_df,
}
row_counts = {}
for fname, df in outputs.items():
    path = os.path.join(HERE, fname)
    df.to_csv(path, index=False)
    row_counts[fname] = len(df)

# ----------------------------------------------------------------------------
# EXCEL WORKBOOK — Meridian-Portfolio-Model.xlsx
# ----------------------------------------------------------------------------
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
THIN = Side(style="thin", color="D0D0D0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_sheet(ws, df, money_cols=(), pct_cols=(), num_cols=()):
    for c_idx, col in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=c_idx, value=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=False), start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = BORDER
            colname = df.columns[c_idx - 1]
            if colname in money_cols:
                cell.number_format = '$#,##0'
            elif colname in pct_cols:
                cell.number_format = '0.0"%"'
            elif colname in num_cols:
                cell.number_format = '#,##0'
    # widths
    for c_idx, col in enumerate(df.columns, start=1):
        maxlen = max([len(str(col))] + [len(str(v)) for v in df[col].head(200).tolist()])
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(maxlen + 2, 10), 34)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


# --- Portfolio Summary (one row per property w/ TTM KPIs) ---
os_2025 = operating_df[operating_df["month"].str.startswith("2025")]
ttm_noi = os_2025.groupby("property_id")["net_operating_income"].sum()
ttm_egi = os_2025.groupby("property_id")["effective_gross_income"].sum()
loan_bal = loans_df.groupby("property_id")["current_balance"].sum()
loan_dscr = loans_df.groupby("property_id")["current_dscr"].mean()

summary_rows = []
for p in properties:
    pid = p["property_id"]
    noi = float(ttm_noi.get(pid, 0))
    val = p["current_valuation"]
    cap = round(noi / val * 100, 2) if val else 0
    summary_rows.append({
        "property_id": pid,
        "property_name": p["property_name"],
        "type": p["property_type"],
        "class": p["asset_class"],
        "market": p["market"],
        "rentable_sqft_or_units": p["rentable_sqft"],
        "occupancy_pct": float(props_df.loc[props_df.property_id == pid, "current_occupancy_pct"].iloc[0]),
        "noi_ttm": round(noi, 0),
        "current_valuation": val,
        "implied_cap_rate_pct": cap,
        "loan_balance": int(loan_bal.get(pid, 0)),
        "dscr": round(float(loan_dscr.get(pid, 0)), 2),
    })
summary_df = pd.DataFrame(summary_rows)

# --- Rent Roll Snapshot (current month, occupied) ---
snap = rent_roll_df[(rent_roll_df["month"] == "2025-12-01") &
                    (rent_roll_df["occupancy_status"] == "Occupied")].copy()
snap = snap.merge(leases_df[["lease_id", "tenant_name", "lease_type", "expiration_date"]],
                  on="lease_id", how="left")
snap = snap[["property_id", "unit_id", "tenant_name", "lease_type", "suite_sqft",
             "base_rent_scheduled", "cam_reimbursement", "scheduled_total",
             "amount_collected", "delinquency_amount", "expiration_date"]]

# --- Debt Schedule ---
debt = loans_df[["loan_id", "property_id", "lender", "loan_type", "origination_date",
                 "maturity_date", "original_balance", "current_balance", "interest_rate",
                 "rate_type", "ltv_at_origination", "current_dscr", "index"]].copy()

# --- 5yr NOI Trend (property x year pivot) ---
os_all = operating_df.copy()
os_all["year"] = os_all["month"].str[:4]
noi_pivot = os_all.pivot_table(index="property_id", columns="year",
                               values="net_operating_income", aggfunc="sum").reset_index()
noi_pivot = noi_pivot.merge(props_df[["property_id", "property_name"]], on="property_id")
cols = ["property_id", "property_name"] + [c for c in noi_pivot.columns if c.isdigit()]
noi_pivot = noi_pivot[cols].round(0)

wb = Workbook()
ws1 = wb.active
ws1.title = "Portfolio Summary"
style_sheet(ws1, summary_df,
            money_cols=("noi_ttm", "current_valuation", "loan_balance"),
            pct_cols=("occupancy_pct", "implied_cap_rate_pct"),
            num_cols=("rentable_sqft_or_units",))

ws2 = wb.create_sheet("Rent Roll Snapshot")
style_sheet(ws2, snap,
            money_cols=("base_rent_scheduled", "cam_reimbursement", "scheduled_total",
                        "amount_collected", "delinquency_amount"),
            num_cols=("suite_sqft",))

ws3 = wb.create_sheet("Debt Schedule")
style_sheet(ws3, debt,
            money_cols=("original_balance", "current_balance"),
            pct_cols=("ltv_at_origination",))

ws4 = wb.create_sheet("5yr NOI Trend")
year_cols = [c for c in noi_pivot.columns if c.isdigit()]
style_sheet(ws4, noi_pivot, money_cols=tuple(year_cols))

xlsx_path = os.path.join(HERE, "Meridian-Portfolio-Model.xlsx")
wb.save(xlsx_path)

# ----------------------------------------------------------------------------
# Print summary + write row counts for README
# ----------------------------------------------------------------------------
print("=== Meridian Property Group data pack generated ===")
total = 0
for fname, cnt in row_counts.items():
    size = os.path.getsize(os.path.join(HERE, fname))
    total += cnt
    print(f"  {fname:28s} {cnt:>8,} rows   {size/1024:>8.1f} KB")
xsz = os.path.getsize(xlsx_path)
print(f"  {'Meridian-Portfolio-Model.xlsx':28s} {'4 tabs':>8}       {xsz/1024:>8.1f} KB")
print(f"  {'TOTAL data rows':28s} {total:>8,}")

# stash row counts to a temp json for README step
import json
with open(os.path.join(HERE, "_rowcounts.json"), "w") as f:
    json.dump(row_counts, f)
