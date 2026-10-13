# Operator Data Pack — Claude Cowork Workshop

Real, messy-enough, **fully synthetic** operating data for two industries — built for the **Claude Cowork** workshop (AdVenture Media). Point Claude at a folder, ask for a dashboard, and watch it turn hundreds of thousands of rows into something a board would actually look at.

Everything here is invented. No real people, no real PHI, no real companies' books. But the *shape and texture* match what an operator in these businesses deals with every day — five years of it.

---

## Pick your pack

### 🏢 [`real-estate-portfolio/`](./real-estate-portfolio) — Meridian Property Group
A commercial + multifamily operator. 28 properties (office, retail, industrial, multifamily, mixed-use) across the Sun Belt and Northeast, about $1.77B in current valuations (8 sold during the period), 2021–2025.

Rent rolls, leases, tenants, the debt stack, property-level operating statements (NOI), CapEx projects, work orders, vendors, property taxes, insurance, and a folder of market comps. **~166,000 rows across 13 files** plus a 4-tab Excel model.

> If you own, manage, or invest in buildings — start here.

### 🏥 [`skilled-nursing-facilities/`](./skilled-nursing-facilities) — Cedar Grove Care Group
A skilled-nursing / senior-care operator. 12 facilities (1,600 licensed beds) across the Midwest and Southeast, 2021–2025.

Residents and admissions, daily census with full payer mix, PDPM case-mix, billing and AR aging, PBJ staffing (HPPD, agency %, turnover), CMS Five-Star, MDS quality measures, survey deficiencies (F-tags), facility P&L, vendors, medical supplies, and insurance. **~135,000 rows across 14 files** plus a 4-tab Excel model.

> If you run facilities, beds, and payers — start here.

---

## How to download

**Recommended — grab the whole thing:**
Click the green **`< > Code`** button at the top of this page → **Download ZIP**. Unzip it, then point Claude Cowork at the folder for your industry.

**Or clone it:**
```bash
git clone https://github.com/isaacjordan1022/operator-data-pack.git
```

You do **not** need both packs. Download the whole repo and just use the folder that matches your business.

---

## What to do with it

Each pack folder has its **own `README.md`** with:
- a plain-English **file dictionary** (what every file and key column means), and
- **four ready-to-run dashboard prompts** written with the advanced data-viz vocabulary we cover in the workshop.

The move: don't ask Claude for "a dashboard." Ask for the *specific* chart types, libraries, and effects. The workshop slide on **Data-Viz Vocabulary** shows you exactly how the same data becomes a far more polished, dynamic dashboard once you say the right words.

The `.xlsx` model in each folder is usually the fastest thing to point Claude at first — it's already a clean, multi-tab snapshot.

Each folder also keeps its `_generate.py` — the deterministic, seeded script that produced the data. Look at it if you're curious how the numbers were built, or fork it to make your own.

---

*Fictional data for training purposes. Made for the Claude Cowork workshop · AdVenture Media.*
