# Meridian Property Group — Portfolio Data Pack

**Fictional operator. Real texture.** Meridian Property Group is a privately held
commercial and multifamily real estate operator running **28 properties** across the
Sun Belt and Northeast — office, retail, industrial/flex, multifamily, and mixed-use —
valued at about **$1.77B** in total (about **$1.29B** across the 20 still held; 8 were sold during the period). This pack is a full back-office
export spanning **five calendar years (Jan 2021 – Dec 2025)** at monthly grain: the
rent roll, operating statements, the debt stack, leasing, CapEx, work orders, taxes,
insurance, transactions, and market comps.

Everything here is **synthetic and deterministic** (seeded, `numpy default_rng(42)`),
but the magnitudes, seasonality, and relationships mirror how a real operator's data
actually looks. It is built for hands-on data-visualization work: point Claude at these
files and build dashboards.

Referential integrity runs through stable IDs: `property_id`, `unit_id`, `tenant_id`,
`lease_id`, `loan_id`, `vendor_id`, `transaction_id`, `project_id`, `comp_id`,
`policy_id`. Every foreign key resolves.

---

## What's inside

| File | Rows | What it is | Key columns |
|---|---:|---|---|
| `properties.csv` | 28 | The portfolio — one row per asset, with location, size, valuation, occupancy | `property_id`, `property_type`, `asset_class`, `latitude`, `longitude`, `acquisition_price`, `current_valuation`, `going_in_cap_rate`, `current_occupancy_pct`, `market`, `submarket` |
| `rent_roll.csv` | 135,060 | **The big one.** Every unit's monthly line for 5 years — scheduled rent, CAM, collections, delinquency, occupancy status | `month`, `property_id`, `unit_id`, `tenant_id`, `lease_id`, `scheduled_total`, `amount_collected`, `delinquency_amount`, `occupancy_status` |
| `leases.csv` | 2,105 | Lease-level terms and the expiration ladder (WALT) | `lease_id`, `property_id`, `unit_id`, `tenant_id`, `lease_type`, `commencement_date`, `expiration_date`, `term_months`, `base_rent_psf_annual`, `annual_escalation_pct`, `ti_allowance_psf`, `status` |
| `tenants.csv` | 2,105 | Tenant directory — industry, credit, contacts | `tenant_id`, `tenant_name`, `industry`, `credit_rating`, `is_national_credit`, `relationship_start` |
| `transactions.csv` | 37 | Acquisitions, dispositions, and a refinance across the hold period | `transaction_id`, `property_id`, `type`, `close_date`, `price`, `cap_rate`, `price_per_sqft_or_unit`, `buyer`, `seller`, `broker_firm`, `debt_amount`, `equity_amount` |
| `loans.csv` | 29 | The debt stack — one+ loan per property, including the refi | `loan_id`, `property_id`, `lender`, `loan_type`, `maturity_date`, `original_balance`, `current_balance`, `interest_rate`, `rate_type`, `ltv_at_origination`, `current_dscr`, `spread_bps`, `index` |
| `operating_statement.csv` | 1,680 | **Hero financial table.** Property × month P&L. `NOI = EGI − total_opex` | `month`, `property_id`, `effective_gross_income`, `property_taxes`, `total_opex`, `net_operating_income`, `capex`, `debt_service`, `cash_flow_after_debt` |
| `capex_projects.csv` | 51 | Capital projects — roof, HVAC, lobby, unit turns; budget vs actual | `project_id`, `property_id`, `category`, `start_date`, `completion_date`, `budget`, `actual_cost`, `status` |
| `vendors.csv` | 39 | Service vendor roster by trade and market | `vendor_id`, `vendor_name`, `service_category`, `primary_market`, `annual_contract_value`, `rating`, `is_preferred` |
| `work_orders.csv` | 24,920 | Maintenance tickets, 5 years, with seasonality and SLA vs resolution | `work_order_id`, `property_id`, `unit_id`, `vendor_id`, `category`, `priority`, `opened_date`, `closed_date`, `cost`, `sla_hours`, `resolution_hours` |
| `property_taxes.csv` | 140 | Property × year tax detail with appeals and abatements | `property_id`, `tax_year`, `assessed_value`, `millage_rate`, `gross_tax`, `appeal_filed`, `abatement_amount`, `net_tax_paid` |
| `insurance_policies.csv` | 61 | Property and portfolio coverage — premiums, deductibles, claims | `policy_id`, `property_id`, `carrier`, `coverage_type`, `insured_value`, `annual_premium`, `deductible`, `claims_in_period` |
| `market_comps.csv` | 62 | Third-party sale and lease comps for benchmarking | `comp_id`, `submarket`, `property_type`, `comp_type`, `date`, `price_or_rent_psf`, `cap_rate` |
| `Meridian-Portfolio-Model.xlsx` | 4 tabs | **Start here for dashboards.** Portfolio Summary, Rent Roll Snapshot, Debt Schedule, 5yr NOI Trend | see tabs below |

**~166,000 total data rows.** `rent_roll.csv` and `work_orders.csv` alone are ~160,000
rows combined — this is meant to feel like tons of data.

### The Excel workbook (`Meridian-Portfolio-Model.xlsx`)

The file attendees will most often point Claude at. Four styled, filterable tabs:

- **Portfolio Summary** — one row per property: NOI (TTM 2025), current valuation,
  implied cap rate, occupancy, loan balance, DSCR.
- **Rent Roll Snapshot** — the current month (Dec 2025), occupied units only, with
  tenant, lease type, scheduled vs collected, and lease expiration.
- **Debt Schedule** — the full loan book derived from `loans.csv`.
- **5yr NOI Trend** — property × year pivot of net operating income.

---

## Deliberate story anomalies

Real portfolios have narratives. These are seeded in on purpose so charts have
something to *say*:

- **Distressed industrial asset (`PROP-0009`, Everline Distribution)** — occupancy slides from ~90% (2021) to
  ~58% (2024) before a partial recovery; valuation is impaired ~28%; DSCR dips below
  1.0x; it's ultimately sold. A classic distressed-asset story.
- **Office lease-up (`PROP-0021`, Watermark Tower)** — acquired in January 2022 well below
  stabilized occupancy (~57% average that year), then leases up to a stabilized ~95% by 2024,
  with elevated marketing spend during the ramp.
- **Big-CapEx year (`PROP-0004`)** — a ~$1.6M capital year in 2023 (lobby, HVAC,
  facade) that dwarfs the ~$170K/yr baseline.
- **Refinance (`PROP-0015`)** — refinanced in mid-2023; carries two `loan_id` records
  (original + the new Life Co loan) and a Refinance row in `transactions.csv`.
- **Chronic delinquent tenant (`TEN-0008`, Redwood Apparel)** — ~50% of scheduled rent
  goes uncollected, dragging one property's collections while the portfolio otherwise
  runs at ~98–99%.

---

## Try these dashboard prompts

Point Claude at the folder (or the Excel workbook) and try:

1. **Portfolio map with an NOI choropleth.** *"Using `properties.csv` and the TTM NOI
   from `operating_statement.csv`, build a deck.gl / Mapbox-style portfolio map that
   plots each asset at its `latitude`/`longitude`, sizes the marker by current
   valuation, and color-encodes a choropleth by NOI-per-square-foot. Add a hover
   tooltip with occupancy and implied cap rate, and cluster by `market`."*

2. **Lease-expiration ladder with a WALT annotation.** *"From `leases.csv` (status =
   Active), build a stacked bar chart of expiring square footage by year and by
   `property_type`, then overlay the weighted-average lease term (WALT) as an annotated
   reference line. Flag the rollover cliff and shade any single year that exceeds 20% of
   total leased SF."*

3. **NOI waterfall from GPR to cash flow.** *"Using `operating_statement.csv` for FY2025,
   build a waterfall that walks Gross Potential Rent → vacancy loss → concessions → EGI →
   each opex line → NOI → CapEx → debt service → cash flow after debt, for the whole
   portfolio and with a per-property drill-down."*

4. **Occupancy vs collections dual-axis, plus a cap-rate scatter vs comps.** *"From
   `rent_roll.csv`, chart monthly portfolio occupancy against the collection rate on a
   dual-axis line and shade the distressed-asset window. Then, from `properties.csv`,
   `operating_statement.csv`, and `market_comps.csv`, build a cap-rate scatter of each
   asset's implied cap rate vs price-per-SF against the market sale comps, with quadrant
   reference lines at the portfolio median."*

---

*Generated by `_generate.py` (seed 42, deterministic). Re-run `python3 _generate.py` to
reproduce byte-for-byte. All names, tenants, and figures are fictional; a few public
storefront brands (Starbucks, Chase, FedEx) appear sparingly for realism only.*
