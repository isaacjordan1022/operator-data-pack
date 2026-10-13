# Cedar Grove Care Group — Operator Data Pack (Skilled Nursing / Senior Care)

> **100% fictional, synthetic data.** No real residents, staff, or PHI. All names are invented
> from fixed pools, all CMS CCNs are fake, and every dollar figure is modeled. Generated
> deterministically by `_generate.py` (seed = 7) — re-running reproduces this pack byte-for-byte.

## The scenario

**Cedar Grove Care Group** is a privately held, mid-market operator of **12 facilities**
(a mix of Skilled Nursing Facilities and a few Assisted Living communities) spread across the
Midwest and Southeast — Columbus, Indianapolis, Nashville, Louisville, St. Louis, Cincinnati,
Charlotte, Atlanta, Memphis, Kansas City, Grand Rapids, and Knoxville. The portfolio runs roughly
**1,600 licensed beds** and served **5,500+ distinct residents** across **10,500+ admissions**
over five full years (**2021-01-01 → 2025-12-31**).

The data is built to be internally consistent (referential integrity via `facility_id`,
`resident_id`, `admission_id`, `vendor_id`, `staff_id`) and to carry the real texture of US
skilled nursing: PDPM case-mix, MDS-derived quality measures, PBJ staffing hours-per-patient-day,
CMS Five-Star ratings, payer mix dominated by Medicaid, survey deficiencies with scope/severity
letters, provider (bed) tax, and GPL/malpractice insurance.

### Deliberate "story" anomalies to discover
The data isn't flat — several facilities carry narratives an analyst can surface:

| Facility | Story |
|---|---|
| **Cedar Grove Bluff City** (Memphis, `facility_id=9`) | The **struggling 2-star** (one of two, with Peachtree; Bluff City has the lower health-inspection and quality stars): ~29% agency staffing, ~68% annualized turnover, the most survey deficiencies at the highest severities, ~$589K in civil monetary penalties, and elevated AR. |
| **Cedar Grove Charlotte South** (`facility_id=7`) | The **turnaround story**: occupancy, HPPD, and quality all trend up over the five years; antipsychotic use falls ~19% → ~11%, agency % and turnover decline. |
| **Cedar Grove Gateway** (St. Louis, `facility_id=5`) | A **rehospitalization spike** from 2022-Q3 through 2023-Q2 (~30% vs a ~23% baseline). |
| **Managed Care payer, portfolio-wide** | The **slow payer**: ~28% of Managed Care AR sits in the 90+ day buckets vs ~14% for Medicaid — an agency-wide collections problem. |

Seasonality is baked in: winter (flu/COVID) census dips, a deeper 2021 COVID trough, and stable
summers.

---

## What's inside

| File | Rows | What it is (key columns) |
|---|---:|---|
| `facilities.csv` | 12 | One row per facility. `facility_id`, `facility_name`, `facility_type` (SNF/SNF+ALF/ALF), city/state/`latitude`/`longitude`, `licensed_beds`, `certified_beds`, CMS Five-Star (`overall_star`, `health_inspection_star`, `staffing_star`, `quality_measure_star`), `medical_director`, `administrator`, `cms_ccn`. |
| `residents.csv` | 5,500 | One row per distinct resident. `resident_id`, name, `gender`, `date_of_birth`, `primary_diagnosis` (CHF, COPD, CVA, hip fx s/p ORIF, dementia, diabetes, sepsis, Parkinson's, CKD…), `secondary_diagnoses_count`. |
| `admissions.csv` | 10,502 | One row per stay (residents can readmit). `admission_id`, `resident_id`, `facility_id`, dates, `admit_source`, `discharge_disposition`, `payer_primary`/`payer_secondary`, `length_of_stay_days`, **PDPM** groups (`pdpm_pt_ot_group`, `pdpm_slp_group`, `pdpm_nursing_group`, `pdpm_nta_score`, `pdpm_cognitive_level`), `case_mix_index`, `room_number`, `unit`. |
| `daily_census.csv` | 21,912 | Facility × day (12 × 1,826). Occupancy plus per-payer census counts (`medicare_census`, `managed_care_census`, `medicaid_census`, `private_census`, `hospice_census`, `va_census`), `skilled_mix_pct`, `admissions_today`, `discharges_today`. **Payer columns sum exactly to `occupied_beds`.** |
| `billing.csv` | 84,262 | Resident-month charge lines. `bill_id`, `admission_id`, `resident_id`, `facility_id`, `service_month`, `payer`, `patient_days`, `daily_rate`, `gross_charges`, `ancillary_charges`, `contractual_adjustment`, `net_revenue`, `amount_collected`. Per-diems by payer are realistic and case-mix-adjusted for skilled payers. |
| `ar_aging.csv` | 4,200 | Facility × payer × month AR snapshot. `current_0_30` → `days_over_120`, `total_ar`. Managed Care runs heavy in 90+. |
| `staffing_pbj.csv` | 720 | Facility × month PBJ staffing. `rn_hppd`, `lpn_hppd`, `cna_hppd`, `total_hppd`, `agency_hours`, `agency_pct`, `employed_ftes`, `turnover_rate_annualized`, `overtime_hours`. |
| `staff.csv` | 1,064 | Employee roster. `staff_id`, `facility_id`, `role` (RN/LPN/CNA/DON/Administrator/Therapist/Dietary/Housekeeping), `hire_date`, `termination_date`, `employment_type` (Employed/Agency/PRN), `hourly_rate`, `status`. |
| `quality_measures.csv` | 240 | Facility × quarter MDS quality measures. Falls w/ injury %, pressure ulcer %, antipsychotic %, rehospitalization %, improved-function %, UTI %, catheter %, weight-loss %. |
| `survey_deficiencies.csv` | 657 | Health-inspection findings. `deficiency_id`, `facility_id`, `survey_date`, `survey_type` (Standard/Complaint), `f_tag` (F-689, F-761, F-812, F-880…), `description`, `scope_severity` (A–L), `corrected_date`, `civil_monetary_penalty`. |
| `financials.csv` | 720 | **HERO table.** Facility × month P&L. Revenue by payer, `nursing_labor`, `agency_labor`, `ancillary_pharmacy`, `ancillary_therapy`, `dietary`, `housekeeping`, `utilities`, `insurance`, `provider_tax`, `property_tax`, `admin_overhead`, `total_expense`, `ebitdar`, `ebitdar_margin_pct`. |
| `vendors.csv` | 18 | Vendor master. `vendor_id`, `vendor_name`, `category` (Pharmacy/Therapy Contract/Medical Supplies/Food Service/Laundry/Waste/Oxygen & DME/Staffing Agency/Lab/Hospice Partner), `annual_spend`, contract dates, `primary_facility_or_ALL`, `rating`, `is_preferred`. |
| `medical_supplies.csv` | 5,040 | Facility × month × category purchasing lines. `category` (Wound Care/Incontinence/Gloves & PPE/Nutrition & Enteral/Catheters/Respiratory/Diabetic), `units`, `unit_cost`, `total_cost`, `on_hand_units`. Incontinence + gloves are the volume drivers. |
| `insurance_policies.csv` | 28 | Coverage schedule. `policy_id`, `facility_id` (or `ALL`), `coverage_type` (GPL / Workers Comp / Property / Cyber / D&O / Auto), `carrier`, policy period, `annual_premium`, `deductible_retention`, `limit`, `open_claims`. GPL/malpractice is the big line for SNFs. |
| `Cedar-Grove-Operations-Model.xlsx` | 4 tabs | Static, styled snapshots derived from the CSVs — **Portfolio Summary**, **Census & Payer Mix**, **Quality Scorecard**, **P&L Trend**. The file most people point Claude at first. |

**Grand total: ~135,000 rows across the CSVs.**

### Referential integrity
- `admissions.resident_id` → `residents.resident_id`
- `admissions.facility_id` / `daily_census.facility_id` / `billing.facility_id` / … → `facilities.facility_id`
- `billing.admission_id` → `admissions.admission_id`
- `medical_supplies.vendor_id` → `vendors.vendor_id`
- `staff.facility_id` → `facilities.facility_id`

### Reference notes on realism
- **Payer mix** (portfolio, 5-yr): Medicaid ~57%, Medicare ~15%, Managed Care ~9%, Private ~10%, Hospice ~5%, VA ~4%.
- **Per-diems**: Medicare ~$650–750, Managed Care ~$450–550, Medicaid ~$230–280, Private ~$300–400, Hospice ~$200–260, case-mix-adjusted for skilled payers.
- **Length of stay**: skilled short-stay median ~25 days; Medicaid custodial median ~250 days (long tail to 900+).
- **Staffing**: total HPPD ~3.4–4.4, RN ~0.5–0.8, LPN ~0.7–1.0, CNA ~2.0–2.6.
- **EBITDAR margin**: portfolio avg ~11%; some facility-months dip negative (struggling site + winter).

---

## Try these dashboard prompts

Point Claude (or your BI tool) at this folder and ask for:

1. **"Build a facility map using `facilities.csv` and the latest month of `daily_census.csv`:
   proportional-symbol markers positioned by `latitude`/`longitude`, sized by current occupied
   census and colored by CMS `overall_star`. Add a hover card with occupancy %, payer mix, and
   EBITDAR margin from `financials.csv`."**

2. **"From `daily_census.csv`, render a 100%-stacked-area chart of payer mix across all 60 months
   for the whole portfolio, then a small-multiples grid of the same — one panel per facility — so
   I can see whether any site's payer mix is shifting. Overlay the 2021 COVID census trough."**

3. **"Using `staffing_pbj.csv`, plot a `total_hppd`-vs-`turnover_rate_annualized` scatter with a
   quadrant risk overlay (low-staffing / high-turnover = danger). Size points by `agency_pct` and
   flag Cedar Grove Bluff City. Then a small-multiples sparkline grid of `total_hppd` over 60
   months, one per facility."**

4. **"Build an AR-aging heatmap from `ar_aging.csv` — payer on one axis, aging bucket
   (`current_0_30` … `days_over_120`) on the other, cell color = share of `total_ar` — and a
   companion waterfall of net collections leakage (`net_revenue` vs `amount_collected` from
   `billing.csv`) by payer. Call out the slow Managed Care payer."**

Other strong starting points: an EBITDAR-margin bridge by facility from `financials.csv`, a
`survey_deficiencies.csv` scope/severity matrix (F-tag × A–L letter) with CMP totals, and a
quality-measure trend board from `quality_measures.csv` that catches the Gateway rehospitalization
spike and the Charlotte South turnaround.

---

## Regenerating

```bash
python3 _generate.py
```

Requires only `pandas`, `numpy`, and `openpyxl` (plus the Python standard library). The fixed seed
means output is fully deterministic.
