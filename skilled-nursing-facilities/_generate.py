#!/usr/bin/env python3
"""
Cedar Grove Care Group — synthetic skilled-nursing / senior-care data pack generator.

FICTIONAL DATA ONLY. No real PHI. Deterministic (seed=7).
Only stdlib + pandas + numpy + openpyxl.

Run:  python3 _generate.py
"""

import random
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# Determinism
# --------------------------------------------------------------------------
SEED = 7
random.seed(SEED)
rng = np.random.default_rng(SEED)

OUT = Path(__file__).resolve().parent

START = date(2021, 1, 1)
END = date(2025, 12, 31)
ALL_DAYS = pd.date_range(START, END, freq="D")
ALL_MONTHS = pd.date_range(START, END, freq="MS")  # month starts
N_DAYS = len(ALL_DAYS)

# --------------------------------------------------------------------------
# Name pools (invented — NO real people)
# --------------------------------------------------------------------------
FIRST_NAMES = [
    "Arthur", "Mildred", "Harold", "Dorothy", "Walter", "Evelyn", "Eugene", "Gladys",
    "Clarence", "Bernice", "Raymond", "Lorraine", "Herbert", "Marjorie", "Willard",
    "Doris", "Norman", "Irene", "Leonard", "Vivian", "Chester", "Beatrice", "Wilbur",
    "Ethel", "Roland", "Gertrude", "Delbert", "Opal", "Vernon", "Hazel", "Floyd",
    "Wilma", "Elmer", "Agnes", "Orville", "Estelle", "Milton", "Frances", "Alvin",
    "Blanche", "Cecil", "Myrtle", "Rufus", "Alma", "Bertram", "Nadine", "Homer",
    "Vera", "Marvin", "Loretta", "Rosa", "Willie", "Pearl", "Otis", "Fern", "Silas",
    "Ida", "Amos", "Cleo", "Ellis", "June", "Reuben", "Nelda", "Enoch", "Verna",
    "Roosevelt", "Odessa", "Booker", "Willa", "Grady", "Lula", "Percy", "Mabel",
    "Curtis", "Bessie", "Isadore", "Retha", "Thaddeus", "Ora", "Ezekiel", "Zelma",
    "Rosalind", "Claude", "Winona", "Lester", "Effie", "Horace", "Cora", "Elwood",
    "Nettie", "Melvin", "Isabel", "Rupert", "Sadie", "Ambrose", "Willetta", "Garland",
    "Modine", "Roscoe", "Della",
]
LAST_NAMES = [
    "Ashcroft", "Bellinger", "Corliss", "Dunmore", "Ellingsworth", "Fetterman",
    "Grishaw", "Halverson", "Ipsley", "Jorgenson", "Kettleman", "Lindqvist",
    "Merriweather", "Nordholm", "Osterhaus", "Pennington", "Quarles", "Rutherford",
    "Stallworth", "Thornbury", "Underhill", "Vandergriff", "Wetherby", "Yarborough",
    "Zellweger", "Applewhite", "Boddington", "Cransley", "Delacroix", "Everhart",
    "Fitzwilliam", "Godfrey", "Hollandsworth", "Ironmonger", "Jessup", "Kilbourne",
    "Lattimore", "Musgrave", "Nickelby", "Ottoman", "Prendergast", "Quimby",
    "Rothwell", "Sedgwick", "Trumbull", "Uxbridge", "Vestergaard", "Wickersham",
    "Yaxley", "Zimmerman", "Ainsworth", "Blackwood", "Carrington", "Doddridge",
    "Fairweather", "Galbraith", "Hawksworth", "Inglethorpe", "Jarndyce",
    "Kingsleigh", "Loxwood", "Mainwaring", "Netherfield", "Oglethorpe", "Pemberton",
    "Ravensworth", "Shackleton", "Tillingham", "Wolverton",
]

STAFF_FIRST = [
    "Amara", "Brianna", "Carlos", "Deja", "Emily", "Farrah", "Gabriel", "Hana",
    "Isaiah", "Jamal", "Kayla", "Leticia", "Marcus", "Nadia", "Omar", "Priya",
    "Quinton", "Rosa", "Samuel", "Tanya", "Uma", "Victor", "Whitney", "Xavier",
    "Yolanda", "Zachary", "Aisha", "Brandon", "Camila", "Derrick", "Elena",
    "Felix", "Grace", "Hassan", "Imani", "Jordan", "Keisha", "Luis", "Monique",
    "Nathan", "Olivia", "Preston", "Renata", "Simone", "Terrance", "Valeria",
]
STAFF_LAST = [
    "Okafor", "Ramirez", "Nguyen", "Patel", "Johnson", "Williams", "Garcia",
    "Robinson", "Martinez", "Washington", "Brooks", "Coleman", "Diaz", "Freeman",
    "Gutierrez", "Hendricks", "Jackson", "Kowalski", "Lozano", "Mbeki", "Ortiz",
    "Powell", "Reyes", "Sanders", "Torres", "Underwood", "Vega", "Whitfield",
]

# --------------------------------------------------------------------------
# 1. FACILITIES
# --------------------------------------------------------------------------
# (name, type, city, state, zip, lat, lng, licensed_beds, year_opened)
FAC_SPEC = [
    ("Cedar Grove of Dublin",        "SNF+ALF", "Dublin",       "OH", "43017", 40.0992, -83.1141, 148, 1998),
    ("Cedar Grove North Indy",       "SNF",     "Indianapolis", "IN", "46220", 39.8680, -86.1450, 132, 2004),
    ("Cedar Grove of Nashville",     "SNF+ALF", "Nashville",    "TN", "37203", 36.1512, -86.7902, 160, 1995),
    ("Cedar Grove Riverbend",        "SNF",     "Louisville",   "KY", "40204", 38.2380, -85.7148, 120, 2001),
    ("Cedar Grove Gateway",          "SNF",     "St. Louis",    "MO", "63108", 38.6480, -90.2610, 138, 1992),
    ("Cedar Grove Queen City",       "SNF+ALF", "Cincinnati",   "OH", "45219", 39.1290, -84.5150, 150, 2007),
    ("Cedar Grove Charlotte South",  "SNF",     "Charlotte",    "NC", "28209", 35.1810, -80.8480, 128, 2011),
    ("Cedar Grove Peachtree",        "SNF+ALF", "Atlanta",      "GA", "30309", 33.7920, -84.3850, 172, 1989),
    ("Cedar Grove Bluff City",       "SNF",     "Memphis",      "TN", "38104", 35.1360, -89.9910, 116, 2003),
    ("Cedar Grove Heartland",        "SNF",     "Kansas City",  "MO", "64111", 39.0530, -94.5900, 124, 2009),
    ("Cedar Grove Grand River",      "ALF",     "Grand Rapids", "MI", "49503", 42.9750, -85.6620, 90,  2013),
    ("Cedar Grove Smoky Ridge",      "SNF",     "Knoxville",    "TN", "37917", 35.9990, -83.9110, 122, 2000),
]

ADMIN_NAMES = [
    "Rebecca Tolliver", "Marcus DeLeÃ³n".replace("Ã³", "o"), "Priya Anand", "Gerald Whitmore",
    "Sandra Ekwueme", "Thomas Radcliffe", "Nia Callahan", "Douglas Reinhardt",
    "Yvette Boudreaux", "Kwame Asante", "Helen Sorensen", "Roberto Fuentes",
]
MED_DIRECTORS = [
    "Dr. Allan Pruitt", "Dr. Sofia Mendel", "Dr. Raymond Chu", "Dr. Denise Farah",
    "Dr. Nathaniel Boone", "Dr. Lucia Fontaine", "Dr. Malik Osei", "Dr. Karen Vasquez",
    "Dr. Peter Halloran", "Dr. Anjali Rao", "Dr. Gordon Bittner", "Dr. Yvonne Castille",
]

# Star profiles — designed anomalies:
#   Fac 9 (Bluff City, Memphis) = the struggling 2-star (high agency/turnover, deficiencies)
#   Fac 7 (Charlotte South)     = the improving facility (opened 2011, trends up)
#   Fac 5 (Gateway St. Louis)   = rehospitalization spike facility
# star tuple: (overall, health_insp, staffing, qm)
STAR_PROFILE = {
    1: (4, 4, 4, 4),
    2: (3, 3, 3, 4),
    3: (4, 4, 3, 5),
    4: (3, 4, 2, 3),
    5: (3, 3, 3, 3),   # rehosp spike
    6: (5, 5, 4, 5),
    7: (3, 2, 3, 3),   # improving (starts weak on paper)
    8: (2, 2, 2, 3),
    9: (2, 1, 2, 2),   # struggling 2-star
    10: (4, 4, 4, 4),
    11: (4, 5, 4, 4),
    12: (3, 3, 3, 3),
}

fac_rows = []
for i, spec in enumerate(FAC_SPEC, start=1):
    name, ftype, city, st, zc, lat, lng, lic, yr = spec
    certified = lic if ftype != "ALF" else int(lic * 0.0)  # ALF has no Medicare-certified beds
    if ftype == "SNF+ALF":
        certified = int(lic * 0.78)
    elif ftype == "SNF":
        certified = int(lic * 0.95)
    ov, hi, sf, qm = STAR_PROFILE[i]
    ccn = f"{rng.integers(15,50):02d}{rng.integers(1000,9999):04d}"  # fake 6-digit CCN
    fac_rows.append({
        "facility_id": i,
        "facility_name": name,
        "facility_type": ftype,
        "address": f"{int(rng.integers(100, 8999))} {random.choice(['Maple','Oak','Elm','Cedar','Grove','Ridge','Willow','Sycamore','Chestnut','Birch'])} {random.choice(['St','Ave','Blvd','Dr','Ln','Pkwy'])}",
        "city": city, "state": st, "zip": zc,
        "latitude": round(lat, 4), "longitude": round(lng, 4),
        "licensed_beds": lic, "certified_beds": certified,
        "year_opened": yr,
        "overall_star": ov, "health_inspection_star": hi,
        "staffing_star": sf, "quality_measure_star": qm,
        "medical_director": MED_DIRECTORS[i - 1],
        "administrator": ADMIN_NAMES[i - 1],
        "cms_ccn": ccn,
    })
facilities = pd.DataFrame(fac_rows)
FAC_IDS = facilities["facility_id"].tolist()
FAC_BEDS = dict(zip(facilities.facility_id, facilities.licensed_beds))
FAC_TYPE = dict(zip(facilities.facility_id, facilities.facility_type))

STRUGGLING_FAC = 9
IMPROVING_FAC = 7
REHOSP_SPIKE_FAC = 5

# --------------------------------------------------------------------------
# Payer economics
# --------------------------------------------------------------------------
PAYERS = ["Medicare", "Managed Care", "Medicaid", "Private Pay", "Hospice", "VA"]
# per-patient-day base rates
PAYER_RATE = {
    "Medicare": 705.0, "Managed Care": 495.0, "Medicaid": 252.0,
    "Private Pay": 345.0, "Hospice": 228.0, "VA": 480.0,
}
# contractual adjustment as fraction of gross (Medicaid/MC discount deeply off "gross")
PAYER_CONTRA = {
    "Medicare": 0.06, "Managed Care": 0.22, "Medicaid": 0.34,
    "Private Pay": 0.02, "Hospice": 0.10, "VA": 0.12,
}
# collection rate — the slow managed-care payer (see AR) collects less/late
PAYER_COLLECT = {
    "Medicare": 0.985, "Managed Care": 0.90, "Medicaid": 0.955,
    "Private Pay": 0.93, "Hospice": 0.97, "VA": 0.96,
}

# --------------------------------------------------------------------------
# 2. RESIDENTS
# --------------------------------------------------------------------------
N_RESIDENTS = 5500
DIAGNOSES = [
    ("Congestive Heart Failure", 0.12),
    ("COPD", 0.10),
    ("Stroke / CVA", 0.10),
    ("Hip Fracture s/p ORIF", 0.11),
    ("Dementia / Alzheimer's", 0.16),
    ("Diabetes w/ Complications", 0.11),
    ("Sepsis Recovery", 0.08),
    ("Parkinson's Disease", 0.06),
    ("Chronic Kidney Disease", 0.07),
    ("Pneumonia", 0.05),
    ("Total Knee Replacement", 0.04),
]
DX_NAMES = [d[0] for d in DIAGNOSES]
DX_P = np.array([d[1] for d in DIAGNOSES])
DX_P = DX_P / DX_P.sum()

res_rows = []
used_names = set()
for rid in range(1, N_RESIDENTS + 1):
    # ensure reasonable name variety
    fn = random.choice(FIRST_NAMES)
    ln = random.choice(LAST_NAMES)
    gender = random.choices(["F", "M"], weights=[0.62, 0.38])[0]  # SNF skews female
    age = int(np.clip(rng.normal(81, 9), 55, 103))
    # dob so age is roughly right as of mid-period
    dob = date(2023 - age, int(rng.integers(1, 13)), int(rng.integers(1, 29)))
    dx = np.random.choice(DX_NAMES, p=DX_P)
    sec = int(np.clip(rng.poisson(4), 0, 12))
    res_rows.append({
        "resident_id": f"R{rid:05d}",
        "first_name": fn, "last_name": ln, "gender": gender,
        "date_of_birth": dob.isoformat(),
        "primary_diagnosis": dx,
        "secondary_diagnoses_count": sec,
    })
residents = pd.DataFrame(res_rows)
RES_IDS = residents["resident_id"].tolist()
RES_DX = dict(zip(residents.resident_id, residents.primary_diagnosis))

# --------------------------------------------------------------------------
# 3. ADMISSIONS
# --------------------------------------------------------------------------
# PDPM component pools
PDPM_PTOT = ["TA", "TB", "TC", "TD", "TE", "TF", "TG", "TI", "TJ", "TK", "TN", "TO", "TP"]
PDPM_SLP = ["SA", "SB", "SC", "SD", "SE", "SF", "SG", "SH", "SI", "SJ", "SK", "SL"]
PDPM_NURSING = ["ES3", "ES2", "ES1", "HDE2", "HBC2", "LBC2", "LBC1", "CBC2", "CBC1",
                "CA2", "CA1", "BAB2", "BAB1", "PA2", "PA1"]
COG_LEVELS = ["Intact", "Mildly Impaired", "Moderately Impaired", "Severely Impaired"]

ADMIT_SOURCE = ["Hospital", "Home", "Other SNF", "ALF"]
ADMIT_SOURCE_P = [0.68, 0.16, 0.09, 0.07]

# Determine per-resident number of admissions (some readmit)
n_adm_per_res = 1 + rng.poisson(1.2, size=N_RESIDENTS)  # avg ~2.2 -> ~12k admissions
n_adm_per_res = np.clip(n_adm_per_res, 1, 6)

def pick_payer_for_admit():
    # payer mix at admission — Medicaid dominant, Medicare skilled entry heavy
    return np.random.choice(
        PAYERS,
        p=[0.24, 0.14, 0.40, 0.10, 0.07, 0.05],
    )

def secondary_payer(primary):
    if primary in ("Medicare", "Managed Care"):
        return random.choices(["Medicaid", "Private Pay", "None"], weights=[0.35, 0.2, 0.45])[0]
    if primary == "Medicaid":
        return random.choices(["Medicare", "None"], weights=[0.1, 0.9])[0]
    return "None"

def los_for(payer, dx):
    if payer in ("Medicare", "Managed Care", "VA"):
        base = rng.lognormal(mean=3.25, sigma=0.45)  # median ~26
        return int(np.clip(base, 5, 120))
    if payer == "Hospice":
        return int(np.clip(rng.lognormal(3.4, 0.7), 3, 400))
    # Medicaid / Private custodial — long stay
    base = rng.lognormal(mean=5.7, sigma=0.75)  # median ~300
    return int(np.clip(base, 20, 1400))

def units_for(fac, dx, payer):
    ftype = FAC_TYPE[fac]
    if dx == "Dementia / Alzheimer's" and random.random() < 0.7:
        return "Memory Care"
    if payer in ("Medicare", "Managed Care", "VA"):
        return "Skilled Hall"
    return "Long-Term Care"

adm_rows = []
adm_counter = 0
for ridx, rid in enumerate(RES_IDS):
    dx = RES_DX[rid]
    n_adm = int(n_adm_per_res[ridx])
    # first admission date spread across the 5 years, weighted earlier a bit
    cursor = START + timedelta(days=int(rng.integers(0, N_DAYS - 30)))
    for a in range(n_adm):
        adm_counter += 1
        fac = int(np.random.choice(FAC_IDS))
        # ALF-only facility: no Medicare skilled
        payer = pick_payer_for_admit()
        if FAC_TYPE[fac] == "ALF" and payer in ("Medicare", "Managed Care"):
            payer = np.random.choice(["Medicaid", "Private Pay", "VA"], p=[0.5, 0.4, 0.1])
        los = los_for(payer, dx)
        admit_date = cursor
        disch_date = admit_date + timedelta(days=los)
        still_in = disch_date > END
        if still_in:
            disch_date_val = None
            los_actual = (END - admit_date).days + 1
            disposition = None
        else:
            disch_date_val = disch_date.isoformat()
            los_actual = los
            if payer in ("Medicare", "Managed Care"):
                disposition = random.choices(
                    ["Home", "Hospital", "Deceased", "Other SNF", "AMA"],
                    weights=[0.58, 0.22, 0.10, 0.07, 0.03])[0]
            else:
                disposition = random.choices(
                    ["Deceased", "Hospital", "Home", "Other SNF", "AMA"],
                    weights=[0.46, 0.24, 0.16, 0.11, 0.03])[0]

        skilled = payer in ("Medicare", "Managed Care", "VA")
        if skilled:
            ptot = random.choice(PDPM_PTOT)
            slp = random.choice(PDPM_SLP)
            nurs = random.choice(PDPM_NURSING)
            nta = int(np.clip(rng.poisson(3.2), 0, 16))
            cmi = round(float(np.clip(rng.normal(1.28, 0.22), 0.75, 2.4)), 3)
        else:
            ptot = ""
            slp = ""
            nurs = random.choice(["CA1", "PA1", "PA2", "BAB1"])
            nta = int(np.clip(rng.poisson(1.4), 0, 9))
            cmi = round(float(np.clip(rng.normal(0.98, 0.15), 0.6, 1.6)), 3)

        cog = np.random.choice(
            COG_LEVELS,
            p=[0.25, 0.30, 0.28, 0.17] if dx != "Dementia / Alzheimer's" else [0.03, 0.15, 0.42, 0.40])

        unit = units_for(fac, dx, payer)
        room = f"{int(rng.integers(1,4))}{int(rng.integers(0,10))}{int(rng.integers(1,3))}{random.choice(['A','B',''])}"

        adm_rows.append({
            "admission_id": f"A{adm_counter:06d}",
            "resident_id": rid,
            "facility_id": fac,
            "admission_date": admit_date.isoformat(),
            "discharge_date": disch_date_val,
            "admit_source": np.random.choice(ADMIT_SOURCE, p=ADMIT_SOURCE_P),
            "discharge_disposition": disposition,
            "payer_primary": payer,
            "payer_secondary": secondary_payer(payer),
            "length_of_stay_days": los_actual,
            "pdpm_pt_ot_group": ptot,
            "pdpm_slp_group": slp,
            "pdpm_nursing_group": nurs,
            "pdpm_nta_score": nta,
            "pdpm_cognitive_level": cog,
            "case_mix_index": cmi,
            "room_number": room,
            "unit": unit,
        })
        # next admission (readmit) starts after a gap in the community
        if disch_date_val is None:
            break
        gap = int(np.clip(rng.lognormal(3.6, 0.8), 10, 500))
        cursor = disch_date + timedelta(days=gap)
        if cursor > END - timedelta(days=10):
            break

admissions = pd.DataFrame(adm_rows)

# --------------------------------------------------------------------------
# 4. DAILY CENSUS  (facility x day)
# --------------------------------------------------------------------------
# Build target payer-mix shares per facility (Medicaid dominant) with variation.
def facility_payer_mix(fac):
    ftype = FAC_TYPE[fac]
    if ftype == "ALF":
        base = {"Medicaid": 0.30, "Private Pay": 0.55, "Medicare": 0.0,
                "Managed Care": 0.0, "Hospice": 0.06, "VA": 0.09}
    else:
        medicaid = float(np.clip(rng.normal(0.60, 0.04), 0.53, 0.66))
        remaining = 1 - medicaid
        # split the remaining share across non-Medicaid payers by these weights
        w = {"Medicare": 0.16, "Managed Care": 0.10, "Private Pay": 0.07,
             "Hospice": 0.05, "VA": 0.04}
        wsum = sum(w.values())
        base = {"Medicaid": medicaid}
        for k, v in w.items():
            base[k] = remaining * v / wsum
    s = sum(base.values())
    return {k: v / s for k, v in base.items()}

FAC_MIX = {f: facility_payer_mix(f) for f in FAC_IDS}

# base occupancy per facility (struggling facility lower)
def base_occ(fac):
    if fac == STRUGGLING_FAC:
        return 0.76
    if fac == IMPROVING_FAC:
        return 0.79  # rises over time (added below)
    return float(np.clip(rng.normal(0.885, 0.03), 0.80, 0.94))

FAC_BASE_OCC = {f: base_occ(f) for f in FAC_IDS}

def seasonal_factor(d):
    # winter dip (Dec-Feb higher acuity but census dips from deaths/hosp), summer stable
    m = d.month
    doy = d.timetuple().tm_yday
    season = -0.028 * np.cos(2 * np.pi * (doy - 15) / 365.0)  # min in mid-Jan
    # COVID dip 2021 winter + delta/omicron late 2021 - early 2022
    covid = 0.0
    if d.year == 2021 and d.month <= 3:
        covid = -0.05
    if (d.year == 2021 and d.month >= 11) or (d.year == 2022 and d.month <= 2):
        covid = -0.045
    return season + covid

census_rows = []
# also track admissions/discharges per fac-day from the admissions table
adm_by_facday = admissions.groupby(["facility_id", "admission_date"]).size()
adm_dates = admissions.copy()
adm_dates["discharge_date_f"] = adm_dates["discharge_date"].fillna("")
disch_by_facday = adm_dates[adm_dates.discharge_date_f != ""].groupby(
    ["facility_id", "discharge_date"]).size()

for fac in FAC_IDS:
    lic = FAC_BEDS[fac]
    mix = FAC_MIX[fac]
    b_occ = FAC_BASE_OCC[fac]
    for di, ts in enumerate(ALL_DAYS):
        d = ts.date()
        occ_pct = b_occ + seasonal_factor(d)
        # improving facility ramps occupancy over the 5 years
        if fac == IMPROVING_FAC:
            occ_pct += 0.11 * (di / N_DAYS)
        # struggling facility declines slightly then partial recovery
        if fac == STRUGGLING_FAC:
            occ_pct += -0.04 * np.sin(np.pi * di / N_DAYS)
        occ_pct += float(rng.normal(0, 0.012))
        occ_pct = float(np.clip(occ_pct, 0.55, 0.99))
        occupied = int(round(occ_pct * lic))
        occupied = min(occupied, lic)

        # distribute across payers
        shares = np.array([mix[p] for p in PAYERS])
        counts = np.floor(shares * occupied).astype(int)
        # distribute remainder
        rem = occupied - counts.sum()
        if rem > 0:
            order = np.argsort(-(shares * occupied - counts))
            for k in range(rem):
                counts[order[k % len(order)]] += 1
        pc = dict(zip(PAYERS, counts))
        skilled_mix = (pc["Medicare"] + pc["Managed Care"] + pc["VA"]) / max(occupied, 1)

        a_today = int(adm_by_facday.get((fac, d.isoformat()), 0))
        dis_today = int(disch_by_facday.get((fac, d.isoformat()), 0))

        census_rows.append({
            "date": d.isoformat(), "facility_id": fac,
            "licensed_beds": lic, "occupied_beds": occupied,
            "occupancy_pct": round(occupied / lic * 100, 1),
            "medicare_census": pc["Medicare"],
            "managed_care_census": pc["Managed Care"],
            "medicaid_census": pc["Medicaid"],
            "private_census": pc["Private Pay"],
            "hospice_census": pc["Hospice"],
            "va_census": pc["VA"],
            "skilled_mix_pct": round(skilled_mix * 100, 1),
            "admissions_today": a_today,
            "discharges_today": dis_today,
        })
daily_census = pd.DataFrame(census_rows)

# Monthly avg census per facility (used by staffing/financials)
dc = daily_census.copy()
dc["month"] = pd.to_datetime(dc["date"]).dt.to_period("M").dt.to_timestamp()
monthly_census = dc.groupby(["facility_id", "month"]).agg(
    avg_daily_census=("occupied_beds", "mean"),
    medicare=("medicare_census", "mean"),
    managed_care=("managed_care_census", "mean"),
    medicaid=("medicaid_census", "mean"),
    private=("private_census", "mean"),
    hospice=("hospice_census", "mean"),
    va=("va_census", "mean"),
).reset_index()

# --------------------------------------------------------------------------
# 5. BILLING  (facility x month x payer, census-driven)
# --------------------------------------------------------------------------
# Revenue is the source-of-truth census (daily_census) x realistic per-diem.
# Each bill line is tied to a representative admission of the same facility+payer
# for referential integrity via admission_id.
#
# Aggregate patient-days per facility x month x payer from daily_census.
PAYER_CENSUS_COL = {
    "Medicare": "medicare_census", "Managed Care": "managed_care_census",
    "Medicaid": "medicaid_census", "Private Pay": "private_census",
    "Hospice": "hospice_census", "VA": "va_census",
}
dcb = daily_census.copy()
dcb["service_month"] = pd.to_datetime(dcb["date"]).dt.to_period("M").dt.to_timestamp()
pd_by = dcb.groupby(["facility_id", "service_month"])[list(PAYER_CENSUS_COL.values())].sum()

# admission pool per facility+payer, for linking bill lines
adm_pool = {}
for row in admissions.itertuples(index=False):
    adm_pool.setdefault((row.facility_id, row.payer_primary), []).append(
        (row.admission_id, row.resident_id, row.case_mix_index))

def link_admission(fac, payer):
    pool = adm_pool.get((fac, payer))
    if not pool:
        # fall back to any admission at that facility
        pool = [v for k, vv in adm_pool.items() if k[0] == fac for v in vv]
    if not pool:
        return ("A000000", RES_IDS[0], 1.0)
    return pool[int(rng.integers(0, len(pool)))]

bill_rows = []
bill_counter = 0
DAYS_IN_MONTH_APPROX = 30
for (fac, m), prow in pd_by.iterrows():
    for payer in PAYERS:
        total_pdays = int(prow[PAYER_CENSUS_COL[payer]])
        if total_pdays <= 0:
            continue
        # split the payer's aggregate patient-days into resident-month bill lines
        # (~one line per resident, each up to ~a full month of days)
        n_lines = max(1, int(round(total_pdays / DAYS_IN_MONTH_APPROX)))
        # allocate patient-days across n_lines
        if n_lines == 1:
            alloc = [total_pdays]
        else:
            raw = rng.uniform(0.5, 1.0, size=n_lines)
            alloc = np.maximum(1, np.round(raw / raw.sum() * total_pdays).astype(int))
            # fix rounding drift
            diff = total_pdays - int(alloc.sum())
            i = 0
            while diff != 0:
                j = i % n_lines
                if diff > 0:
                    alloc[j] += 1; diff -= 1
                elif alloc[j] > 1:
                    alloc[j] -= 1; diff += 1
                i += 1
        for pdays in alloc:
            pdays = int(pdays)
            adm_id, rid, cmi = link_admission(fac, payer)
            base_rate = PAYER_RATE[payer]
            if payer in ("Medicare", "Managed Care", "VA"):
                daily_rate = base_rate * (0.72 + 0.28 * cmi)
            else:
                daily_rate = base_rate * float(rng.normal(1.0, 0.03))
            daily_rate = round(float(daily_rate), 2)
            gross = round(daily_rate * pdays, 2)
            if payer in ("Medicare", "Managed Care", "VA"):
                anc = round(gross * float(rng.uniform(0.10, 0.20)), 2)
            else:
                anc = round(gross * float(rng.uniform(0.03, 0.08)), 2)
            gross_total = round(gross + anc, 2)
            contra = round(gross_total * PAYER_CONTRA[payer] * float(rng.normal(1.0, 0.08)), 2)
            net = round(gross_total - contra, 2)
            collect_rate = PAYER_COLLECT[payer]
            collected = round(net * float(np.clip(rng.normal(collect_rate, 0.03), 0.7, 1.0)), 2)
            bill_counter += 1
            bill_rows.append({
                "bill_id": f"B{bill_counter:07d}",
                "admission_id": adm_id,
                "resident_id": rid,
                "facility_id": fac,
                "service_month": pd.Timestamp(m).date().isoformat(),
                "payer": payer,
                "patient_days": pdays,
                "daily_rate": daily_rate,
                "gross_charges": gross,
                "ancillary_charges": anc,
                "contractual_adjustment": contra,
                "net_revenue": net,
                "amount_collected": collected,
            })
billing = pd.DataFrame(bill_rows)

# --------------------------------------------------------------------------
# 6. AR AGING  (facility x payer x month)
# --------------------------------------------------------------------------
# Aging profile per payer (share in each bucket). One MC payer runs slow.
AR_PROFILE = {
    "Medicare":     [0.62, 0.22, 0.09, 0.04, 0.03],
    "Managed Care": [0.34, 0.22, 0.16, 0.13, 0.15],  # SLOW payer — heavy 90+
    "Medicaid":     [0.48, 0.24, 0.14, 0.08, 0.06],
    "Private Pay":  [0.55, 0.20, 0.11, 0.08, 0.06],
    "Hospice":      [0.60, 0.22, 0.10, 0.05, 0.03],
    "VA":           [0.50, 0.24, 0.13, 0.08, 0.05],
}
bill = billing.copy()
bill["service_month"] = pd.to_datetime(bill["service_month"])
# monthly net by fac x payer -> approximate outstanding AR ~ 1.4 months of net
net_by = bill.groupby(["facility_id", "payer", "service_month"])["net_revenue"].sum().reset_index()
ar_rows = []
for fac in FAC_IDS:
    for m in ALL_MONTHS:
        for payer in PAYERS:
            recent = net_by[(net_by.facility_id == fac) & (net_by.payer == payer) &
                            (net_by.service_month <= m) &
                            (net_by.service_month > m - pd.offsets.MonthBegin(3))]
            if recent.empty:
                continue
            monthly_net = recent["net_revenue"].mean()
            # struggling facility carries more AR
            ar_mult = 1.75 if fac == STRUGGLING_FAC else 1.45
            total_ar = monthly_net * ar_mult
            prof = np.array(AR_PROFILE[payer])
            prof = prof * rng.normal(1.0, 0.05, size=5)
            prof = np.clip(prof, 0.01, None)
            prof = prof / prof.sum()
            buckets = np.round(total_ar * prof, 2)
            ar_rows.append({
                "as_of_month": m.date().isoformat(),
                "facility_id": fac,
                "payer": payer,
                "current_0_30": buckets[0],
                "days_31_60": buckets[1],
                "days_61_90": buckets[2],
                "days_91_120": buckets[3],
                "days_over_120": buckets[4],
                "total_ar": round(float(buckets.sum()), 2),
            })
ar_aging = pd.DataFrame(ar_rows)

# --------------------------------------------------------------------------
# 7. STAFFING PBJ  (facility x month)
# --------------------------------------------------------------------------
staff_rows = []
for row in monthly_census.itertuples(index=False):
    fac = row.facility_id
    m = row.month
    adc = row.avg_daily_census
    days = pd.Period(m, freq="M").days_in_month
    # target HPPD by facility — struggling low, high star high
    ov_star = STAR_PROFILE[fac][0]
    base_total_hppd = 3.35 + 0.16 * (ov_star - 1) + float(rng.normal(0, 0.06))
    if fac == STRUGGLING_FAC:
        base_total_hppd = float(np.clip(rng.normal(3.25, 0.08), 3.0, 3.5))
    if fac == IMPROVING_FAC:
        # rises over the period
        yfrac = (pd.Timestamp(m) - pd.Timestamp(START)).days / N_DAYS
        base_total_hppd = 3.4 + 0.55 * yfrac + float(rng.normal(0, 0.05))
    total_hppd = float(np.clip(base_total_hppd, 2.9, 4.4))
    # component split
    rn_hppd = round(float(np.clip(0.60 + 0.05 * (ov_star - 3) + rng.normal(0, 0.04), 0.42, 0.85)), 3)
    lpn_hppd = round(float(np.clip(0.85 + rng.normal(0, 0.05), 0.65, 1.05)), 3)
    cna_hppd = round(float(np.clip(total_hppd - rn_hppd - lpn_hppd, 1.9, 2.7)), 3)
    total_hppd = round(rn_hppd + lpn_hppd + cna_hppd, 3)

    patient_days = adc * days
    rn_hours = round(rn_hppd * patient_days, 1)
    lpn_hours = round(lpn_hppd * patient_days, 1)
    cna_hours = round(cna_hppd * patient_days, 1)
    total_hours = round(rn_hours + lpn_hours + cna_hours, 1)

    if fac == STRUGGLING_FAC:
        agency_pct = float(np.clip(rng.normal(0.28, 0.05), 0.14, 0.42))
        turnover = float(np.clip(rng.normal(0.68, 0.06), 0.5, 0.9))
    else:
        agency_pct = float(np.clip(rng.normal(0.09, 0.04), 0.0, 0.25))
        turnover = float(np.clip(rng.normal(0.42 - 0.03 * (ov_star - 3), 0.05), 0.22, 0.62))
    if fac == IMPROVING_FAC:
        yfrac = (pd.Timestamp(m) - pd.Timestamp(START)).days / N_DAYS
        agency_pct = max(0.02, agency_pct - 0.06 * yfrac)
        turnover = max(0.28, turnover - 0.14 * yfrac)

    agency_hours = round(total_hours * agency_pct, 1)
    employed_ftes = round(total_hours * (1 - agency_pct) / (days / 30.4 * 173.3) * (30.4 / days) * 173.3 / 173.3, 1)
    employed_ftes = round((total_hours * (1 - agency_pct)) / 173.3, 1)
    overtime_hours = round(total_hours * float(np.clip(rng.normal(0.06, 0.02), 0.01, 0.15)), 1)

    staff_rows.append({
        "month": pd.Timestamp(m).date().isoformat(),
        "facility_id": fac,
        "avg_daily_census": round(adc, 1),
        "rn_hours": rn_hours, "lpn_hours": lpn_hours, "cna_hours": cna_hours,
        "total_nursing_hours": total_hours,
        "rn_hppd": rn_hppd, "lpn_hppd": lpn_hppd, "cna_hppd": cna_hppd,
        "total_hppd": total_hppd,
        "agency_hours": agency_hours,
        "agency_pct": round(agency_pct * 100, 1),
        "employed_ftes": employed_ftes,
        "turnover_rate_annualized": round(turnover * 100, 1),
        "overtime_hours": overtime_hours,
    })
staffing_pbj = pd.DataFrame(staff_rows)

# --------------------------------------------------------------------------
# 8. STAFF  (roster)
# --------------------------------------------------------------------------
ROLE_MIX = [
    ("CNA", 0.46), ("LPN", 0.18), ("RN", 0.12), ("Therapist", 0.06),
    ("Dietary", 0.07), ("Housekeeping", 0.07), ("Administrator", 0.02), ("DON", 0.02),
]
ROLE_RATE = {
    "CNA": (16, 24), "LPN": (26, 34), "RN": (34, 46), "Therapist": (38, 55),
    "Dietary": (14, 20), "Housekeeping": (14, 19), "Administrator": (48, 72),
    "DON": (44, 62),
}
staff_list = []
sc = 0
for fac in FAC_IDS:
    # struggling facility has more staff churn -> more roster rows
    n_staff = int(np.clip(FAC_BEDS[fac] * (0.9 if fac == STRUGGLING_FAC else 0.65), 30, 200))
    for _ in range(n_staff):
        sc += 1
        role = random.choices([r[0] for r in ROLE_MIX], weights=[r[1] for r in ROLE_MIX])[0]
        emp_type = random.choices(["Employed", "Agency", "PRN"],
                                  weights=[0.72 if fac != STRUGGLING_FAC else 0.55,
                                           0.13 if fac != STRUGGLING_FAC else 0.30, 0.15])[0]
        hire = START + timedelta(days=int(rng.integers(-1500, N_DAYS - 30)))
        # termination probability higher at struggling facility
        term_prob = 0.55 if fac == STRUGGLING_FAC else 0.34
        terminated = random.random() < term_prob
        if terminated:
            tenure = int(np.clip(rng.lognormal(5.2, 0.8), 30, 1600))
            term = hire + timedelta(days=tenure)
            if term > END:
                term = None
                status = "Active"
            else:
                status = "Terminated"
        else:
            term = None
            status = "Active"
        lo, hi = ROLE_RATE[role]
        rate = round(float(rng.uniform(lo, hi)) * (1.25 if emp_type == "Agency" else 1.0), 2)
        staff_list.append({
            "staff_id": f"S{sc:05d}",
            "facility_id": fac,
            "role": role,
            "hire_date": max(hire, date(2016, 1, 1)).isoformat(),
            "termination_date": term.isoformat() if term else None,
            "employment_type": emp_type,
            "hourly_rate": rate,
            "status": status,
        })
staff = pd.DataFrame(staff_list)

# --------------------------------------------------------------------------
# 9. QUALITY MEASURES  (facility x quarter)
# --------------------------------------------------------------------------
QUARTERS = pd.period_range(START, END, freq="Q")
qm_rows = []
for fac in FAC_IDS:
    qm_star = STAR_PROFILE[fac][3]
    for qi, q in enumerate(QUARTERS):
        qfrac = qi / (len(QUARTERS) - 1)
        # baselines worse for low-QM-star facilities
        sev = (5 - qm_star)  # 0..3
        falls = np.clip(rng.normal(2.6 + 0.6 * sev, 0.4), 0.5, 7)
        pu = np.clip(rng.normal(4.5 + 1.1 * sev, 0.6), 1.0, 12)
        anti = np.clip(rng.normal(13 + 2.5 * sev, 1.5), 6, 30)
        rehosp = np.clip(rng.normal(19 + 2.0 * sev, 1.4), 12, 34)
        improved = np.clip(rng.normal(66 - 2.5 * sev, 2.5), 45, 82)
        uti = np.clip(rng.normal(2.4 + 0.5 * sev, 0.3), 0.5, 6)
        cath = np.clip(rng.normal(2.0 + 0.4 * sev, 0.3), 0.3, 5)
        wl = np.clip(rng.normal(6.0 + 0.8 * sev, 0.6), 2, 14)

        # IMPROVING facility trends down on bad measures over time
        if fac == IMPROVING_FAC:
            falls -= 1.4 * qfrac; pu -= 3.0 * qfrac; anti -= 6 * qfrac
            rehosp -= 5 * qfrac; improved += 8 * qfrac; uti -= 1.0 * qfrac
        # REHOSP spike facility: bump rehosp mid-period (2022 Q3 - 2023 Q2)
        if fac == REHOSP_SPIKE_FAC:
            q_ts = q.to_timestamp()
            if pd.Timestamp("2022-07-01") <= q_ts <= pd.Timestamp("2023-06-30"):
                rehosp += 9.0
        # struggling facility generally worse and volatile
        if fac == STRUGGLING_FAC:
            falls += 0.8; pu += 1.5; anti += 3; rehosp += 3; improved -= 4

        qm_rows.append({
            "facility_id": fac,
            "quarter": str(q),
            "long_stay_falls_with_injury_pct": round(float(np.clip(falls, 0.3, 9)), 2),
            "pressure_ulcer_pct": round(float(np.clip(pu, 0.5, 15)), 2),
            "antipsychotic_pct": round(float(np.clip(anti, 4, 34)), 2),
            "rehospitalization_rate_pct": round(float(np.clip(rehosp, 10, 40)), 2),
            "improved_function_pct": round(float(np.clip(improved, 40, 88)), 2),
            "uti_pct": round(float(np.clip(uti, 0.3, 7)), 2),
            "catheter_pct": round(float(np.clip(cath, 0.2, 6)), 2),
            "weight_loss_pct": round(float(np.clip(wl, 1.5, 16)), 2),
        })
quality_measures = pd.DataFrame(qm_rows)

# --------------------------------------------------------------------------
# 10. SURVEY DEFICIENCIES
# --------------------------------------------------------------------------
FTAGS = [
    ("F-689", "Free of Accident Hazards / Supervision / Devices"),
    ("F-761", "Label/Store Drugs and Biologicals"),
    ("F-812", "Food Procurement, Store/Prepare/Serve - Sanitary"),
    ("F-880", "Infection Prevention & Control"),
    ("F-684", "Quality of Care"),
    ("F-758", "Free from Unnecessary Psychotropic Meds/PRN Use"),
    ("F-641", "Accuracy of Assessments (MDS)"),
    ("F-656", "Develop/Implement Comprehensive Care Plan"),
    ("F-725", "Sufficient Nursing Staff"),
    ("F-550", "Resident Dignity and Respect"),
    ("F-609", "Reporting of Alleged Violations"),
    ("F-686", "Treatment/Svcs to Prevent/Heal Pressure Ulcers"),
]
SCOPE_SEV = list("ABCDEFGHIJKL")
# weights: struggling facility gets heavier severities
def sev_weights(fac):
    if fac == STRUGGLING_FAC:
        return [0.02, 0.03, 0.05, 0.10, 0.14, 0.16, 0.12, 0.12, 0.10, 0.08, 0.05, 0.03]
    return [0.10, 0.14, 0.18, 0.20, 0.14, 0.10, 0.06, 0.04, 0.02, 0.01, 0.005, 0.005]

def cmp_for_sev(letter):
    idx = SCOPE_SEV.index(letter)
    if idx <= 4:  # A-E generally no CMP
        return 0.0
    base = (idx - 4) * float(rng.uniform(1500, 6500))
    return round(base, 2)

surv_rows = []
dc_id = 0
for fac in FAC_IDS:
    hi_star = STAR_PROFILE[fac][1]
    # one standard (annual) survey per year + complaint surveys
    for yr in range(2021, 2026):
        # annual standard survey
        survey_date = date(yr, int(rng.integers(2, 12)), int(rng.integers(1, 28)))
        n_defs = int(np.clip(rng.poisson(6 if hi_star >= 4 else (12 if fac == STRUGGLING_FAC else 9)), 1, 26))
        for _ in range(n_defs):
            dc_id += 1
            ftag, desc = random.choice(FTAGS)
            sev = np.random.choice(SCOPE_SEV, p=np.array(sev_weights(fac)) / sum(sev_weights(fac)))
            corrected = survey_date + timedelta(days=int(rng.integers(14, 75)))
            surv_rows.append({
                "deficiency_id": f"D{dc_id:05d}",
                "facility_id": fac,
                "survey_date": survey_date.isoformat(),
                "survey_type": "Standard",
                "f_tag": ftag,
                "description": desc,
                "scope_severity": sev,
                "corrected_date": corrected.isoformat(),
                "civil_monetary_penalty": cmp_for_sev(sev),
            })
        # complaint surveys (struggling facility gets more)
        n_complaints = int(rng.poisson(2.2 if fac == STRUGGLING_FAC else 0.7))
        for _ in range(n_complaints):
            c_date = date(yr, int(rng.integers(1, 13)), int(rng.integers(1, 28)))
            n_cdefs = int(np.clip(rng.poisson(2.5), 1, 8))
            for _ in range(n_cdefs):
                dc_id += 1
                ftag, desc = random.choice(FTAGS)
                sev = np.random.choice(SCOPE_SEV, p=np.array(sev_weights(fac)) / sum(sev_weights(fac)))
                corrected = c_date + timedelta(days=int(rng.integers(10, 60)))
                surv_rows.append({
                    "deficiency_id": f"D{dc_id:05d}",
                    "facility_id": fac,
                    "survey_date": c_date.isoformat(),
                    "survey_type": "Complaint",
                    "f_tag": ftag,
                    "description": desc,
                    "scope_severity": sev,
                    "corrected_date": corrected.isoformat(),
                    "civil_monetary_penalty": cmp_for_sev(sev),
                })
survey_deficiencies = pd.DataFrame(surv_rows)

# --------------------------------------------------------------------------
# 11. FINANCIALS  (facility x month) — HERO TABLE
# --------------------------------------------------------------------------
# Revenue by payer from billing net; expenses modeled off census + staffing.
bill_m = billing.copy()
bill_m["service_month"] = pd.to_datetime(bill_m["service_month"])
rev_by = bill_m.groupby(["facility_id", "service_month", "payer"])["net_revenue"].sum().unstack(fill_value=0)
rev_by = rev_by.reset_index()

staff_idx = staffing_pbj.copy()
staff_idx["month"] = pd.to_datetime(staff_idx["month"])
staff_idx = staff_idx.set_index(["facility_id", "month"])

fin_rows = []
for fac in FAC_IDS:
    for m in ALL_MONTHS:
        sub = rev_by[(rev_by.facility_id == fac) & (rev_by.service_month == m)]
        def gv(col):
            return float(sub[col].iloc[0]) if (not sub.empty and col in sub.columns) else 0.0
        medicare_rev = gv("Medicare")
        mc_rev = gv("Managed Care")
        medicaid_rev = gv("Medicaid")
        private_rev = gv("Private Pay")
        hospice_rev = gv("Hospice")
        va_rev = gv("VA")
        other_rev = round((medicare_rev + mc_rev + medicaid_rev + private_rev + hospice_rev + va_rev)
                          * float(rng.uniform(0.015, 0.035)), 2)  # misc (beauty shop, guest meals, etc.)
        total_rev = round(medicare_rev + mc_rev + medicaid_rev + private_rev + hospice_rev + va_rev + other_rev, 2)

        # staffing-driven labor
        try:
            srow = staff_idx.loc[(fac, m)]
            total_nurse_hours = float(srow["total_nursing_hours"])
            agency_hours = float(srow["agency_hours"])
            adc = float(srow["avg_daily_census"])
        except KeyError:
            total_nurse_hours = 0.0; agency_hours = 0.0; adc = 0.0

        # Nursing labor is the dominant SNF cost (~45-52% of revenue).
        blended_wage = float(rng.normal(37.0, 1.4))   # fully-loaded (wages + benefits/taxes)
        agency_wage = blended_wage * 1.6
        nursing_labor = round((total_nurse_hours - agency_hours) * blended_wage, 2)
        agency_labor = round(agency_hours * agency_wage, 2)

        # ancillary costs — therapy contract + pharmacy
        anc_therapy = round(total_rev * float(rng.uniform(0.09, 0.13)), 2)
        anc_pharmacy = round(total_rev * float(rng.uniform(0.05, 0.08)), 2)
        dietary = round(adc * 30.4 * float(rng.uniform(11.5, 14.5)), 2)
        housekeeping = round(adc * 30.4 * float(rng.uniform(4.0, 5.5)), 2)
        utilities = round(FAC_BEDS[fac] * float(rng.uniform(260, 360)), 2)
        insurance = round(FAC_BEDS[fac] * float(rng.uniform(220, 320)), 2)  # GPL heavy
        provider_tax = round(adc * 30.4 * float(rng.uniform(16, 24)), 2)   # bed/provider tax per pt-day
        property_tax = round(FAC_BEDS[fac] * float(rng.uniform(110, 180)), 2)
        admin_overhead = round(total_rev * float(rng.uniform(0.08, 0.11)), 2)

        total_exp = round(nursing_labor + agency_labor + anc_therapy + anc_pharmacy + dietary +
                          housekeeping + utilities + insurance + provider_tax + property_tax +
                          admin_overhead, 2)
        # EBITDAR = earnings before interest, taxes, depreciation, amortization & rent.
        # No rent/depreciation/interest lines are modeled, so operating income == EBITDAR.
        ebitdar = round(total_rev - total_exp, 2)
        margin = round(ebitdar / total_rev * 100, 2) if total_rev > 0 else 0.0

        fin_rows.append({
            "month": pd.Timestamp(m).date().isoformat(),
            "facility_id": fac,
            "total_revenue": total_rev,
            "medicare_revenue": round(medicare_rev, 2),
            "managed_care_revenue": round(mc_rev, 2),
            "medicaid_revenue": round(medicaid_rev, 2),
            "private_revenue": round(private_rev, 2),
            "hospice_revenue": round(hospice_rev, 2),
            "other_revenue": other_rev,
            "nursing_labor": nursing_labor,
            "agency_labor": agency_labor,
            "ancillary_pharmacy": anc_pharmacy,
            "ancillary_therapy": anc_therapy,
            "dietary": dietary,
            "housekeeping": housekeeping,
            "utilities": utilities,
            "insurance": insurance,
            "provider_tax": provider_tax,
            "property_tax": property_tax,
            "admin_overhead": admin_overhead,
            "total_expense": total_exp,
            "ebitdar": ebitdar,
            "ebitdar_margin_pct": margin,
        })
financials = pd.DataFrame(fin_rows)

# --------------------------------------------------------------------------
# 12. VENDORS
# --------------------------------------------------------------------------
VENDOR_SPEC = [
    ("MidStates Pharmacy Solutions", "Pharmacy", "ALL"),
    ("Bluegrass LTC Pharmacy", "Pharmacy", 4),
    ("Ascend Rehab Partners", "Therapy Contract", "ALL"),
    ("Momentum Therapy Group", "Therapy Contract", 8),
    ("Guardian Medical Supply Co.", "Medical Supplies", "ALL"),
    ("HeartlandFresh Food Service", "Food Service", "ALL"),
    ("Crisp Linen & Laundry", "Laundry", "ALL"),
    ("EverClean Waste Management", "Waste", "ALL"),
    ("Breathe Easy Oxygen & DME", "Oxygen & DME", "ALL"),
    ("Premier Nurse Staffing", "Staffing Agency", "ALL"),
    ("OnCall Healthcare Staffing", "Staffing Agency", 9),
    ("Precision Clinical Labs", "Lab", "ALL"),
    ("Compassus Hospice Partners", "Hospice Partner", "ALL"),
    ("Cornerstone Incontinence Supply", "Medical Supplies", "ALL"),
    ("Apex Glove & PPE Distributors", "Medical Supplies", "ALL"),
    ("Summit Wound Care Products", "Medical Supplies", "ALL"),
    ("Riverside Dietary Consultants", "Food Service", 3),
    ("Sterling Environmental Services", "Waste", 6),
]
vend_rows = []
for i, (vn, cat, pf) in enumerate(VENDOR_SPEC, start=1):
    scale = {
        "Pharmacy": (1.2e6, 3.4e6), "Therapy Contract": (1.5e6, 4.2e6),
        "Medical Supplies": (0.4e6, 1.6e6), "Food Service": (0.9e6, 2.6e6),
        "Laundry": (0.2e6, 0.6e6), "Waste": (0.08e6, 0.25e6),
        "Oxygen & DME": (0.15e6, 0.5e6), "Staffing Agency": (0.8e6, 3.8e6),
        "Lab": (0.2e6, 0.7e6), "Hospice Partner": (0.0, 0.05e6),
    }[cat]
    spend = round(float(rng.uniform(*scale)), 2)
    cs = date(2019 + int(rng.integers(0, 5)), int(rng.integers(1, 13)), 1)
    ce = date(cs.year + int(rng.integers(2, 5)), cs.month, 1)
    vend_rows.append({
        "vendor_id": f"V{i:03d}",
        "vendor_name": vn,
        "category": cat,
        "annual_spend": spend,
        "contract_start": cs.isoformat(),
        "contract_end": ce.isoformat(),
        "primary_facility_or_ALL": pf,
        "rating": round(float(np.clip(rng.normal(4.0, 0.5), 2.5, 5.0)), 1),
        "is_preferred": bool(random.random() < 0.6),
    })
vendors = pd.DataFrame(vend_rows)
SUPPLY_VENDORS = vendors[vendors.category == "Medical Supplies"]["vendor_id"].tolist()

# --------------------------------------------------------------------------
# 13. MEDICAL SUPPLIES  (facility x month x category)
# --------------------------------------------------------------------------
SUPPLY_CATS = {
    "Incontinence": (2.2, 0.55),   # (units-per-census-day factor, unit_cost mean)
    "Gloves & PPE": (6.5, 0.09),
    "Wound Care": (0.35, 4.20),
    "Nutrition & Enteral": (0.30, 6.80),
    "Catheters": (0.06, 9.50),
    "Respiratory": (0.10, 7.20),
    "Diabetic": (0.20, 2.30),
}
sup_rows = []
sup_id = 0
mc_map = monthly_census.set_index(["facility_id", "month"])["avg_daily_census"].to_dict()
for fac in FAC_IDS:
    for m in ALL_MONTHS:
        adc = mc_map.get((fac, pd.Timestamp(m)), FAC_BEDS[fac] * 0.85)
        days = pd.Period(m, freq="M").days_in_month
        census_days = adc * days
        for cat, (fct, ucmean) in SUPPLY_CATS.items():
            sup_id += 1
            vend = random.choice(SUPPLY_VENDORS)
            units = int(np.clip(census_days * fct * float(rng.normal(1.0, 0.08)), 1, None))
            unit_cost = round(float(np.clip(rng.normal(ucmean, ucmean * 0.1), ucmean * 0.7, ucmean * 1.4)), 3)
            total = round(units * unit_cost, 2)
            on_hand = int(units * float(rng.uniform(0.15, 0.45)))
            sup_rows.append({
                "purchase_id": f"P{sup_id:06d}",
                "facility_id": fac,
                "month": pd.Timestamp(m).date().isoformat(),
                "vendor_id": vend,
                "category": cat,
                "units": units,
                "unit_cost": unit_cost,
                "total_cost": total,
                "on_hand_units": on_hand,
            })
medical_supplies = pd.DataFrame(sup_rows)

# --------------------------------------------------------------------------
# 14. INSURANCE POLICIES
# --------------------------------------------------------------------------
COVERAGES = [
    ("General & Professional Liability", "Sentinel Casualty Group", (85000, 240000), (100000, 250000), "3M/5M aggregate"),
    ("Workers Compensation", "Ironclad Comp Mutual", (60000, 160000), (0, 0), "Statutory"),
    ("Property", "Highland Property Insurers", (28000, 70000), (25000, 50000), "Replacement Cost"),
    ("Cyber", "DataShield Underwriters", (12000, 30000), (25000, 50000), "2M"),
    ("D&O", "Meridian Executive Lines", (18000, 42000), (50000, 100000), "5M"),
    ("Auto", "RoadGuard Fleet Insurance", (9000, 22000), (5000, 10000), "1M CSL"),
]
ins_rows = []
pid = 0
for cov, carrier, prem_r, ded_r, limit in COVERAGES:
    # GPL and WC are per-facility; others are ALL (portfolio master policy)
    if cov in ("General & Professional Liability", "Workers Compensation"):
        targets = FAC_IDS
    else:
        targets = ["ALL"]
    for t in targets:
        pid += 1
        # struggling facility pays more GPL, has more open claims
        prem_mult = 1.6 if (t == STRUGGLING_FAC and cov == "General & Professional Liability") else 1.0
        prem = round(float(rng.uniform(*prem_r)) * prem_mult, 2)
        ded = round(float(rng.uniform(*ded_r)), 2) if ded_r[1] > 0 else 0.0
        ps = date(2025, 1, 1)
        pe = date(2025, 12, 31)
        if cov == "General & Professional Liability":
            open_claims = int(rng.poisson(4.5 if t == STRUGGLING_FAC else 1.3))
        elif cov == "Workers Compensation":
            open_claims = int(rng.poisson(2.5 if t == STRUGGLING_FAC else 1.1))
        else:
            open_claims = int(rng.poisson(0.6))
        ins_rows.append({
            "policy_id": f"IP{pid:03d}",
            "facility_id": t,
            "coverage_type": cov,
            "carrier": carrier,
            "policy_period_start": ps.isoformat(),
            "policy_period_end": pe.isoformat(),
            "annual_premium": prem,
            "deductible_retention": ded,
            "limit": limit,
            "open_claims": open_claims,
        })
insurance_policies = pd.DataFrame(ins_rows)

# --------------------------------------------------------------------------
# WRITE CSVs
# --------------------------------------------------------------------------
csv_specs = {
    "facilities.csv": facilities,
    "residents.csv": residents,
    "admissions.csv": admissions,
    "daily_census.csv": daily_census,
    "billing.csv": billing,
    "ar_aging.csv": ar_aging,
    "staffing_pbj.csv": staffing_pbj,
    "staff.csv": staff,
    "quality_measures.csv": quality_measures,
    "survey_deficiencies.csv": survey_deficiencies,
    "financials.csv": financials,
    "vendors.csv": vendors,
    "medical_supplies.csv": medical_supplies,
    "insurance_policies.csv": insurance_policies,
}
for fname, df in csv_specs.items():
    df.to_csv(OUT / fname, index=False)

# --------------------------------------------------------------------------
# EXCEL WORKBOOK — Cedar-Grove-Operations-Model.xlsx
# --------------------------------------------------------------------------
from openpyxl import Workbook

HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(bold=True, size=14, color="1F3A5F")
THIN = Side(style="thin", color="D0D0D0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center")

def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER

def autosize(ws):
    for col in ws.columns:
        maxlen = 0
        letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is not None:
                maxlen = max(maxlen, len(str(cell.value)))
        ws.column_dimensions[letter].width = min(max(maxlen + 2, 10), 40)

wb = Workbook()

# --- Tab 1: Portfolio Summary ---
ws = wb.active
ws.title = "Portfolio Summary"
ws["A1"] = "Cedar Grove Care Group — Portfolio Summary (latest 12 months)"
ws["A1"].font = TITLE_FONT
latest_month = pd.Timestamp(ALL_MONTHS[-1])
last12 = ALL_MONTHS[-12:]

fin_l12 = financials.copy()
fin_l12["month"] = pd.to_datetime(fin_l12["month"])
fin_l12 = fin_l12[fin_l12["month"].isin(pd.to_datetime(last12))]

staff_l12 = staffing_pbj.copy()
staff_l12["month"] = pd.to_datetime(staff_l12["month"])
staff_l12 = staff_l12[staff_l12["month"].isin(pd.to_datetime(last12))]

# current month census by facility
dc_cur = daily_census.copy()
dc_cur["month"] = pd.to_datetime(dc_cur["date"]).dt.to_period("M").dt.to_timestamp()
dc_cur = dc_cur[dc_cur["month"] == latest_month]

hdr = ["Facility", "State", "Type", "Lic Beds", "Occupancy %", "Medicaid %", "Medicare %",
       "Mgd Care %", "Private %", "Overall Star", "EBITDAR Margin %", "Total HPPD", "Turnover %"]
ws.append([])  # row2 blank
for j, h in enumerate(hdr, start=1):
    ws.cell(row=3, column=j, value=h)
style_header(ws, 3, len(hdr))

r = 4
for fac in FAC_IDS:
    frow = facilities[facilities.facility_id == fac].iloc[0]
    fcur = dc_cur[dc_cur.facility_id == fac]
    occ = round(fcur["occupancy_pct"].mean(), 1) if not fcur.empty else 0
    occ_beds = fcur["occupied_beds"].mean() if not fcur.empty else 1
    def pct(col):
        return round(fcur[col].mean() / occ_beds * 100, 1) if not fcur.empty and occ_beds else 0
    ebmargin = round(fin_l12[fin_l12.facility_id == fac]["ebitdar_margin_pct"].mean(), 1)
    hppd = round(staff_l12[staff_l12.facility_id == fac]["total_hppd"].mean(), 2)
    turn = round(staff_l12[staff_l12.facility_id == fac]["turnover_rate_annualized"].mean(), 1)
    vals = [frow.facility_name, frow.state, frow.facility_type, int(frow.licensed_beds),
            occ, pct("medicaid_census"), pct("medicare_census"), pct("managed_care_census"),
            pct("private_census"), int(frow.overall_star), ebmargin, hppd, turn]
    for j, v in enumerate(vals, start=1):
        cell = ws.cell(row=r, column=j, value=v)
        cell.border = BORDER
        if j >= 4:
            cell.alignment = CENTER
    r += 1
autosize(ws)
ws.freeze_panes = "A4"

# --- Tab 2: Census & Payer Mix (current month) ---
ws2 = wb.create_sheet("Census & Payer Mix")
ws2["A1"] = f"Census & Payer Mix — {latest_month.strftime('%B %Y')}"
ws2["A1"].font = TITLE_FONT
hdr2 = ["Facility", "Occupied Beds", "Occupancy %", "Medicare", "Managed Care", "Medicaid",
        "Private", "Hospice", "VA", "Skilled Mix %"]
for j, h in enumerate(hdr2, start=1):
    ws2.cell(row=3, column=j, value=h)
style_header(ws2, 3, len(hdr2))
r = 4
for fac in FAC_IDS:
    fcur = dc_cur[dc_cur.facility_id == fac]
    if fcur.empty:
        continue
    frow = facilities[facilities.facility_id == fac].iloc[0]
    vals = [frow.facility_name,
            int(round(fcur["occupied_beds"].mean())),
            round(fcur["occupancy_pct"].mean(), 1),
            int(round(fcur["medicare_census"].mean())),
            int(round(fcur["managed_care_census"].mean())),
            int(round(fcur["medicaid_census"].mean())),
            int(round(fcur["private_census"].mean())),
            int(round(fcur["hospice_census"].mean())),
            int(round(fcur["va_census"].mean())),
            round(fcur["skilled_mix_pct"].mean(), 1)]
    for j, v in enumerate(vals, start=1):
        cell = ws2.cell(row=r, column=j, value=v)
        cell.border = BORDER
        if j >= 2:
            cell.alignment = CENTER
    r += 1
autosize(ws2)
ws2.freeze_panes = "A4"

# --- Tab 3: Quality Scorecard (latest quarter) ---
ws3 = wb.create_sheet("Quality Scorecard")
latest_q = str(QUARTERS[-1])
ws3["A1"] = f"Quality Scorecard — {latest_q}"
ws3["A1"].font = TITLE_FONT
hdr3 = ["Facility", "QM Star", "Falls w/ Injury %", "Pressure Ulcer %", "Antipsychotic %",
        "Rehospitalization %", "Improved Function %", "UTI %", "Catheter %", "Weight Loss %"]
for j, h in enumerate(hdr3, start=1):
    ws3.cell(row=3, column=j, value=h)
style_header(ws3, 3, len(hdr3))
qm_latest = quality_measures[quality_measures.quarter == latest_q]
r = 4
for fac in FAC_IDS:
    frow = facilities[facilities.facility_id == fac].iloc[0]
    q = qm_latest[qm_latest.facility_id == fac].iloc[0]
    vals = [frow.facility_name, int(frow.quality_measure_star),
            q.long_stay_falls_with_injury_pct, q.pressure_ulcer_pct, q.antipsychotic_pct,
            q.rehospitalization_rate_pct, q.improved_function_pct, q.uti_pct,
            q.catheter_pct, q.weight_loss_pct]
    for j, v in enumerate(vals, start=1):
        cell = ws3.cell(row=r, column=j, value=v)
        cell.border = BORDER
        if j >= 2:
            cell.alignment = CENTER
    r += 1
autosize(ws3)
ws3.freeze_panes = "A4"

# --- Tab 4: P&L Trend (facility x year) ---
ws4 = wb.create_sheet("P&L Trend")
ws4["A1"] = "P&L Trend — Revenue & EBITDAR by Facility x Year"
ws4["A1"].font = TITLE_FONT
fin_y = financials.copy()
fin_y["year"] = pd.to_datetime(fin_y["month"]).dt.year
piv = fin_y.groupby(["facility_id", "year"]).agg(
    total_revenue=("total_revenue", "sum"),
    ebitdar=("ebitdar", "sum")).reset_index()
years = sorted(fin_y["year"].unique())
hdr4 = ["Facility"] + [f"{y} Revenue" for y in years] + [f"{y} EBITDAR" for y in years]
for j, h in enumerate(hdr4, start=1):
    ws4.cell(row=3, column=j, value=h)
style_header(ws4, 3, len(hdr4))
r = 4
for fac in FAC_IDS:
    frow = facilities[facilities.facility_id == fac].iloc[0]
    row_vals = [frow.facility_name]
    for y in years:
        sub = piv[(piv.facility_id == fac) & (piv.year == y)]
        row_vals.append(round(float(sub["total_revenue"].iloc[0]), 0) if not sub.empty else 0)
    for y in years:
        sub = piv[(piv.facility_id == fac) & (piv.year == y)]
        row_vals.append(round(float(sub["ebitdar"].iloc[0]), 0) if not sub.empty else 0)
    for j, v in enumerate(row_vals, start=1):
        cell = ws4.cell(row=r, column=j, value=v)
        cell.border = BORDER
        if j >= 2:
            cell.number_format = "#,##0"
            cell.alignment = CENTER
    r += 1
autosize(ws4)
ws4.freeze_panes = "B4"

wb.save(OUT / "Cedar-Grove-Operations-Model.xlsx")

# --------------------------------------------------------------------------
# ROW COUNT REPORT
# --------------------------------------------------------------------------
print("=== Cedar Grove Care Group — data pack generated ===")
for fname, df in csv_specs.items():
    print(f"{fname:32s} {len(df):>8,} rows  x {len(df.columns):>2} cols")
print(f"{'Cedar-Grove-Operations-Model.xlsx':32s}  (4 tabs)")
print(f"\nTotal residents: {len(residents):,}")
print(f"Total admissions: {len(admissions):,}")
print(f"Total billing lines: {len(billing):,}")
print(f"Total daily census rows: {len(daily_census):,}")
grand = sum(len(df) for df in csv_specs.values())
print(f"GRAND TOTAL rows across CSVs: {grand:,}")
