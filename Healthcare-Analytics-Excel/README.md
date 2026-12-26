# Healthcare & Hospital Analytics Dashboard (Excel)

A self-contained, macro-free Microsoft Excel Data Analytics portfolio project analyzing **55,500 hospital admission records** across **39,876 distinct hospital names**, **6 medical conditions**, and **5 insurance providers** (`May 2019 – May 2024`).

All data cleaning, feature engineering, reconciliation checks, PivotTables, dynamic KPIs, native Slicers, PivotCharts, and business recommendations live inside **one standalone `.xlsx` workbook** (`Healthcare_Analytics_Dashboard.xlsx`) — no VBA macros, external links, add-ins, Power BI files, or companion apps required.

![Healthcare & Hospital Analytics Dashboard](screenshots/dashboard.png)

---

## Project Overview & Business Objectives

- **Primary Deliverable**: `Healthcare_Analytics_Dashboard.xlsx` (7 worksheets, macro-free `.xlsx`, opens directly on `Dashboard`).
- **Objectives**:
  1. Preserve original source data for auditability while creating a clean, enriched Excel Table (`CleanDataTable`).
  2. Quantify admission volume, billing distribution, length of stay (LOS), payer mix, emergency utilization, and hospital concentration.
  3. Deliver an executive-ready, interactive dashboard synchronized via **6 native Excel Slicers**.
  4. Audit data quality rigorously (duplicates, negative billing, outliers, partial-year boundaries, synthetic data signatures) without silently discarding records.
  5. Translate findings into honest, evidence-based operational recommendations that distinguish observed patterns from causal claims.

---

## Repository Structure

```text
Healthcare-Analytics-Excel/
├── Healthcare_Analytics_Dashboard.xlsx   # Single self-contained Excel workbook (7 sheets)
├── README.md                             # Portfolio documentation
├── .gitignore                            # Excludes lock/temp/cache/credential files
└── screenshots/
    └── dashboard.png                     # Direct Excel export of Dashboard (no PII shown)
```

---

## Dataset Profile & Governance

- **Source File**: `healthcare_dataset.csv` (**55,500 rows × 15 columns**).
- **Date Range**: Admissions `2019-05-08` to `2024-05-07`; Discharges `2019-05-09` to `2024-06-06` (`61` calendar months; `2019` and `2024` are partial years).
- **Unit of Analysis**: **1 row = 1 hospital admission record** (not necessarily a unique patient). Repeated names are retained and never counted as unique patients.
- **Currency Assumption**: Source CSV contains **no currency column or ISO code**. **USD (`$`)** is assumed for display formatting based on US insurance provider names (`Medicare`, `Blue Cross`, `Aetna`, `Cigna`, `UnitedHealthcare`) and explicitly labeled (`USD*`) throughout the workbook.
- **Data Quality Audit Summary** (all rows retained & flagged in `Clean_Data`):
  - Missing values: `0`
  - Whitespace issues / invalid dates / invalid numerics: `0`
  - Negative or zero-day stays: `0` (all stays span `1–30` days)
  - Exact full-row duplicates (after Name casing normalization): **`534` duplicate pairs** (`1,068` rows involved; repeat copies total **`$13,363,704.17`** billing). Flagged in `[Is Exact Duplicate]`, reconciled on `Analysis`.
  - Negative billing entries: **`108` records** totaling **`-$53,924.53`** (min `-$2,008.49`). Flagged in `[Billing Flag]`.
  - Billing outliers: `426` records `< $1,000` (incl. negatives) and `458` records `> $50,000` (max `$52,764.28`).
  - Synthetic name casing: `49,992` distinct raw names collapse to `40,235` after trimming and Proper Case standardization.
  - Hospital naming artifact: `4,776` rows end with a trailing comma (e.g., `Hernandez Rogers and Vang,`). Preserved verbatim; stripping trailing commas yields the exact same `39,876` unique strings.
- **Synthetic Data & Licensing Note**: Statistical uniformity tests (`Chi² p > 0.10` across all categorical features, `ANOVA p > 0.05` on Billing and LOS), mixed-case Faker-style names, and comma-scrambled hospital names strongly indicate a **synthetic dataset**. The original upstream source license is **not verified** inside this project folder — confirm redistribution rights before publishing publicly. No patient or doctor names appear in `Dashboard` or `screenshots/dashboard.png`.

---

## Workbook Sheet Guide (7 Worksheets)

| # | Sheet | Purpose & Contents |
|---|---|---|
| 1 | **`Dashboard`** | Default opening sheet. Navy/teal executive banner, dynamic filter status strip, **6 KPI cards**, **6 native Excel Slicers**, **4 primary PivotCharts**, and **2 secondary deep-dive PivotCharts**. Gridlines hidden. |
| 2 | **`Clean_Data`** | Formatted Excel Table (`CleanDataTable`, 55,500 × 29): 15 cleaned source fields + `Record ID` + 13 derived & data-quality flag columns using fast O(1) Excel formulas (`Admission Year`, `Admission Month`, `Month Name`, `Month Start`, `Year-Month`, `Quarter`, `Length of Stay Days`, `Age Group`, `Billing per Day`, `Billing Flag`, `Stay Flag`, `Is Exact Duplicate`, `Data Quality Flag`). |
| 3 | **`Raw_Data`** | Original `healthcare_dataset.csv` preserved verbatim in `RawDataTable` (55,500 × 15) for full audit traceability. |
| 4 | **`Analysis`** | Live formula reconciliation (`Raw_Data` vs `Clean_Data` vs deduplicated total), Python/SciPy statistical uniformity & ANOVA test table, live-formula Age Group summary table, and **8 PivotTables** driving the Dashboard (incl. hidden helper `PT_DistinctHosp`). |
| 5 | **`Insights`** | 10 quantified evidence-based findings + 8 practical operational recommendations + pattern vs. causality disclaimer. |
| 6 | **`Data_Dictionary`** | Complete 29-column schema catalog, cleaning rules, duplicate/outlier handling policy, currency note, and KPI formula logic. |
| 7 | **`README`** | In-workbook user guide, navigation table, filter/reset instructions, refresh guide, and limitations. |

---

## Dashboard Features & KPI Definitions

### 6 Synchronized KPI Cards (All Respond to Active Slicers)

| KPI Card | Definition / Formula Logic | Full Dataset Value |
|---|---|---|
| **Total Admission Records** | `COUNT` of `Record ID` in active view (`PT_KPIs`). Returns `0` on no-match. | **`55,500`** |
| **Total Billing Amount\*** | `SUM` of `Billing Amount` in USD\* (includes 108 negative adjustments). | **`$1.42B`** (`$1,417,432,043.40`) |
| **Average Billing Amount\*** | `Total Billing ÷ Total Admission Records` (`"No Data"` when 0 records match). | **`$25,539.32`** |
| **Average Length of Stay** | `AVERAGE` of `(Discharge Date − Admission Date)` in days (`"No Data"` on 0 match). | **`15.51 days`** (`15.5090`) |
| **Distinct Hospitals** | Dynamic `COUNT` of unique matching hospital rows inside helper PivotTable `PT_DistinctHosp` (connected to all 6 slicers, Grand Totals OFF). Returns `0` on no-match. | **`39,876`** |
| **Emergency Admission %** | `Emergency Records ÷ Total Admission Records` via `SUMIF` on `PT_AdmType` (`"No Data"` on 0 match). | **`32.9%`** (`32.92%`) |

### 6 Synchronized PivotCharts

1. **Monthly Admissions Trend** (Line) — Chronological `Month Start` axis (`May 2019` → `May 2024`, 61 months), `0`-based Y-axis.
2. **Admissions by Medical Condition** (Horizontal Bar) — Sorted descending top-to-bottom (`Arthritis` 9,308 → `Asthma` 9,185).
3. **Total Billing by Insurance Provider (USD\*)** (Column) — Sorted descending (`Cigna` `$287.1M` → `Aetna` `$278.9M`).
4. **Admission Type Distribution** (Doughnut) — `Elective` 33.6%, `Urgent` 33.5%, `Emergency` 32.9%.
5. **Top 10 Hospitals by Total Billing (USD\*)** (Horizontal Bar, Secondary Area) — Native PivotTable Top-10 Value Filter (`Johnson PLC` `$1.08M` → `Smith Group` `$807K`).
6. **Average Length of Stay by Medical Condition** (Horizontal Bar, Secondary Area) — **0–20 day axis** (un-truncated scale to avoid exaggerating the 0.28-day spread).

### 6 Native Excel Slicers

Connected to **all 8 PivotTables** via a single shared `PivotCache` (`CleanDataTable`):
`Admission Year` · `Gender` · `Admission Type` · `Insurance Provider` · `Medical Condition` · `Hospital` (scrollable/searchable in Excel 365).

---

## Key Excel Techniques Used

- Structured Excel Tables (`RawDataTable`, `CleanDataTable`) with auto-filling calculated columns.
- Shared `PivotCache` architecture synchronizing **8 PivotTables**, **6 PivotCharts**, and **6 native Slicers**.
- Exact dynamic **Distinct Count** without Power Pivot/Data Model bloat using a hidden Grand-Total-off helper PivotTable (`PT_DistinctHosp`) + `COUNT`.
- Safe `IF`/`ISNUMBER`/`SUMIF` KPI bindings (avoiding bare `GETPIVOTDATA` `#REF!` errors on filtered/zero-match slices).
- Non-volatile O(1) Excel formulas across 55,500 rows for fast recalculation.
- Locale-independent `[$$-409]` USD formatting tokens on KPIs and chart axes so `$` renders properly across Windows regional settings.
- Honest visualization scaling (0-based axes, partial-year disclosure, chronological date sorting).

---

## Key Quantified Findings (Full Dataset, `n = 55,500`)

1. **Steady Annual Volume (Boundary Effect)**: Full years `2020–2023` average `11,065` admissions/year (`10,931–11,285`). Lower counts in `2019` (`7,387`) and `2024` (`3,854`) reflect partial extract boundaries (`May 8, 2019` – `May 7, 2024`).
2. **Even Condition Mix**: All 6 conditions fall between `9,185` (`Asthma`) and `9,308` (`Arthritis`) admissions (`Chi² p = 0.9415`).
3. **Billing Anomalies**: Total billing reaches `$1.42B` (avg `$25,539.32`, median `$25,538.07`); `108` negative entries total `-$53,924.53` and `458` exceed `$50,000`.
4. **Balanced Payer Share**: `Cigna` leads (`$287.1M`, `11,249` records) and `Aetna` is lowest (`$278.9M`, `10,913` records); average billing per claim differs by `< $170` across insurers (`ANOVA p = 0.757`).
5. **Admission Types & Emergency Share**: `Elective` `33.6%`, `Urgent` `33.5%`, `Emergency` `32.9%` (peaked at `34.2%` in `2020`).
6. **Extreme Hospital Fragmentation**: `39,876` distinct hospital strings (avg `1.39` records/hospital); Top 10 combined represent just `$9.48M` (`0.67%`) of total billing.
7. **Uniform Length of Stay**: All stays are `1–30` days (mean `15.51`, median `15.0`); condition averages span only `15.42` (`Diabetes`) to `15.70` (`Asthma`) days (`ANOVA p = 0.324`).
8. **Test Results Independence**: `Abnormal` (`33.6%`), `Normal` (`33.4%`), and `Inconclusive` (`33.1%`) show no statistically significant difference in Billing (`p = 0.529`) or LOS (`p = 0.684`).

See the **`Insights`** worksheet inside the workbook for all 10 findings and 8 operational recommendations.

---

## How to Open, Filter & Refresh

1. **Open**: Open `Healthcare_Analytics_Dashboard.xlsx` in Microsoft Excel 2016/2019/2021/365. No macro warning will appear (`.xlsx`).
2. **Filter**: Click any button in the 6 left-rail slicers. Hold `Ctrl` (or toggle the checkmark Multi-Select icon) to select multiple items.
3. **Reset to All**: Click the **clear-filter icon (funnel with red X)** in the top-right corner of each slicer header.
4. **Refresh After Adding Data**:
   - Append cleaned rows directly below `CleanDataTable` on `Clean_Data` (derived columns auto-fill).
   - Press **`Ctrl + Alt + F5`** (or `Data → Refresh All`) to rebuild the PivotCache and update all 8 PivotTables, KPIs, Distinct Hospitals count, and charts.

---

## Quality Assurance & Verification Results

Verified using Microsoft Excel 16.0 (Build 20625) COM automation against independent Python/pandas calculations:

| Verification Check | Independent Pandas | Excel Live Workbook | Result |
|---|---|---|---|
| Full Dataset Reconciliation (`Raw_Data` vs `Clean_Data`) | `55,500` / `$1,417,432,043.40` | `55,500` / `$1,417,432,043.40` | **PASS** |
| Filter Combo 1 (`2022 + Female + Diabetes`) | `969` / `$24,872,330.85` / `855` hosp / `33.54%` Emerg | `969` / `$24,872,330.85` / `855` hosp / `33.54%` Emerg | **PASS** |
| Filter Combo 2 (`Medicare + Emergency`) | `3,675` / `$94,065,641.30` / `3,175` hosp / `100.00%` | `3,675` / `$94,065,641.30` / `3,175` hosp / `100.00%` | **PASS** |
| Filter Combo 3 (`2024 + Male + Cancer + Medicare + Emergency`) | `9` / `$262,507.28` / `9` hosp / `100.00%` | `9` / `$262,507.28` / `9` hosp / `100.0%` | **PASS** |
| `PT_Monthly` Chronological Sorting | `61` months (`2019-05` → `2024-05`) | `61` rows (`May 2019` → `Jun 2019` → ... → `May 2024`) | **PASS** |
| `PT_Top10Hosp` Top-10 Filter & Order | #1 `Johnson PLC` (`$1,084,202.69`), #10 `Smith Group` (`$806,631.29`) | Exact match (`10` items) | **PASS** |
| Reset All Slicers | `55,500` / `39,876` hosp / `32.92%` Emerg | `55,500` / `39,876` hosp / `32.9%` Emerg | **PASS** |
| Zero-Match KPI Formula Behavior (simulated blank input) | `0` / `$0` / `"No Data"` / `0` / `"No Data"` | `0` / `$0` / `"No Data"` / `0` / `"No Data"` + alert bar | **PASS** |
| Formula Errors (`Dashboard`, `Insights`, `Data_Dictionary`, `README`) | `0` | `0` | **PASS** |
| Macro-free & No External Links | `HasVBProject = False`, `0` links | `HasVBProject = False`, `NONE` | **PASS** |

### Known Limitations & Manual Verification Checklist

- **Automated Hospital Slicer Test**: Programmatic COM iteration over all `39,876` Hospital slicer items was skipped due to per-item recalculation overhead. Quick manual check in Excel Desktop:
  1. Type `Johnson PLC` into the `Hospital` slicer search box (or scroll to it) and click it → verify KPIs update cleanly (`38` records, `1` distinct hospital).
  2. With `Johnson PLC` selected, click `2024` in `Admission Year` → verify `1` record (`$27,118.76`).
  3. Select a hospital present only in `2019` (e.g., `Powers Miller, and Flores`) + `2024` → verify `0` / `No Data` status alert appears with no `#REF!` or `#DIV/0!`.
  4. Click the funnel-X icon on both slicers to confirm return to `55,500` records.
- **Locale Digit Grouping**: The exact-dollar subtitle beneath the Total Billing KPI (`J9`) uses `TEXT(...,"[$$-409]#,##0")`, which renders `$` cleanly across locales but inherits Windows regional comma grouping (e.g., `$1,41,74,32,043` on en-IN Windows vs `$1,417,432,043` on en-US Windows). The primary card value (`$1.42B`) and all chart labels are unaffected.
