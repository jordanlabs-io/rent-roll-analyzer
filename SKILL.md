---
name: rent-roll-analyzer
description: >
  Analyze rent rolls and generate professional underwriting-grade unit mix Excel workbooks.
  Use this skill whenever the user provides a rent roll file (Excel, CSV, PDF, or pasted data),
  mentions unit mix analysis, asks about loss-to-lease, GPR, occupancy metrics, or needs to
  normalize messy property management data for underwriting. Also trigger when the user says
  "analyze this rent roll", "process rent roll", "create unit mix", "underwriting analysis",
  or references CRE (commercial real estate) property-level financial data. If a user drops
  an Excel file that looks like it has unit-level data with rents, lease dates, and tenant names,
  this is almost certainly a rent roll — use this skill.
---

# Rent Roll Analyzer

Take any-format rent roll and produce a clean, underwriting-grade unit mix Excel workbook.

This skill exists because rent rolls arrive in wildly inconsistent formats — every property management system (MRI, Yardi, RealPage, Entrata, AppFolio) names columns differently, brokers add their own formatting, and sellers sometimes paste data into blank spreadsheets with no structure at all. The output needs to be consistent and precise enough for an IC memo.

## Workflow

### Step 1: Receive and Detect Format

Determine the input format:
- **Excel (.xlsx/.xls):** Read with openpyxl or the xlsx skill. Look for the header row — it may not be row 1 (property name/address often occupies the first few rows).
- **CSV:** Read as text. Detect delimiter (comma, tab, pipe).
- **PDF:** Extract tabular data. This is the hardest format — tables may span pages, and OCR artifacts are common. Flag any rows that look garbled.
- **Pasted data:** The user may paste tab-separated or space-aligned data directly into the chat. Treat as CSV with tab delimiter.

Find the header row by scanning for a row that contains at least 3 recognizable column names from `references/column-mapping.md`. Everything above the header row is property metadata (name, address, date) — capture it.

### Step 2: Map Columns

Read `references/column-mapping.md` and match each column header to a canonical field name.

**Matching priority:**
1. Exact match (case-insensitive)
2. Substring match (e.g., "Unit Number" matches "unit_number")
3. If ambiguous or unrecognized — ask the user

The column mapping reference covers MRI, Yardi, RealPage, Entrata, AppFolio, and generic broker formats. Pay special attention to the disambiguation rules — "Scheduled Rent" means different things depending on context (see the Market Rent and In-Place Rent sections in the reference).

**Canonical fields:**
- `unit_number` — required
- `floor_plan` — required (construct from beds/baths if missing)
- `sqft` — required
- `market_rent` — required
- `in_place_rent` — required
- `lease_start` — optional
- `lease_end` — optional
- `tenant_name` — optional
- `status` — optional (infer from tenant_name if missing)
- `concessions` — optional (default 0)
- `lease_type` — optional (default "market")
- `move_in_date` — optional
- `renewal` — optional

If a required field can't be mapped, stop and ask the user. Do not guess.

### Step 3: Classify Unit Status

Map every unit's status to one of these canonical values:

| Canonical | Include in unit count? | Include in rent averages? |
|-----------|----------------------|--------------------------|
| `occupied` | Yes | Yes |
| `vacant` | Yes | No |
| `model` | Yes | No |
| `down` | Yes | No |
| `employee` | Yes | No |
| `pre-leased` | Yes | No |

See `references/column-mapping.md` → Status section for the full list of value mappings.

If there's no status column, infer from tenant_name: non-empty = occupied, empty or "Vacant" = vacant. Add this inference to the assumptions list.

**Month-to-month (MTM) tenants:** A tenant whose lease has expired but is still in the unit is occupied (they're still paying rent). Set `mtm: true` for these units. Detect MTM by checking if `lease_end` is in the past and `status` is occupied.

### Step 4: Detect Lease Types

Check for a lease type or program column. If found, classify each unit:

| Canonical | Indicators |
|-----------|-----------|
| `market` | No program designation, or explicitly "Market", "Conventional" |
| `affordable` | LIHTC, Tax Credit, Section 8, AMI restriction, HUD, affordable, income-restricted |
| `commercial` | Commercial, retail, office, non-residential |

If the property has mixed lease types, the Excel output will automatically separate them with subtotals. If all units are market-rate (the most common case), no special handling is needed.

### Step 5: Build Normalized JSON

Construct the JSON payload that the Python script expects:

```json
{
  "property": {
    "name": "Property Name",
    "address": "123 Main St, City, ST 12345",
    "as_of_date": "2026-03-13"
  },
  "units": [
    {
      "unit_number": "101",
      "floor_plan": "1BR/1BA",
      "sqft": 750,
      "market_rent": 1200,
      "in_place_rent": 1150,
      "lease_start": "2025-06-01",
      "lease_end": "2026-05-31",
      "tenant_name": "John Smith",
      "status": "occupied",
      "concessions": 0,
      "lease_type": "market",
      "move_in_date": "2025-06-01",
      "renewal": true,
      "mtm": false
    }
  ],
  "anomalies": [],
  "assumptions": []
}
```

**Data cleaning during normalization:**
- Strip currency symbols and commas from rent values
- Parse dates into YYYY-MM-DD format
- Normalize status values to lowercase canonical form
- Set `mtm: true` if lease_end is past and unit is occupied
- Default concessions to 0 if missing
- Default lease_type to "market" if missing

### Step 6: Run Anomaly Detection

Before passing data to the script, scan for these anomalies and add them to the `anomalies` array:

**Rent outliers** (severity: warning)
- Within each floor plan group, flag units where in-place rent deviates more than 15% from the group average, or more than 1.5 standard deviations
- Message: "In-place rent of $X is Y% above/below floor plan average of $Z"

**Expired and expiring leases** (severity: warning for expiring, critical for expired)
- Leases that expired more than 60 days ago (and unit is still occupied = MTM)
- Leases expiring within the next 60 days

**Lease concentration risk** (severity: warning)
- If more than 25% of leases expire in any single month within the next 12 months
- Message: "X units (Y%) have leases expiring in [Month Year]"

**Data quality flags** (severity: info)
- Units with $0 market rent but occupied status
- Units with $0 in-place rent but occupied status
- Duplicate unit numbers
- Missing square footage on any unit
- Occupied units with no lease dates

### Step 7: Generate Excel

Write the JSON to a temp file and run the bundled Python script:

```bash
python3 scripts/generate_unit_mix.py --input /tmp/rent_roll_data.json --output "[PropertyName]_Unit_Mix.xlsx"
```

The script requires `openpyxl`. If not installed, run `pip install openpyxl` first.

The script produces a 3-sheet workbook:
1. **Unit Mix Summary** — grouped by floor plan with property totals, GPR, current billable, LTL
2. **Rent Roll Detail** — one row per unit, sorted by unit number, with calculated fields
3. **Anomalies** — all flagged items color-coded by severity

The script prints a JSON summary to stdout — capture it for the report in step 8.

### Step 8: Report Summary

After generating the Excel file, present a quick summary to the user:

```
Property: [Name]
As of: [Date]
Units: [Total] ([Occupied] occupied, [Vacant] vacant)
Occupancy: [X]%
GPR (Monthly): $[X] | Annual: $[X]
Current Billable (Monthly): $[X] | Annual: $[X]
Loss-to-Lease (Monthly): $[X] ([X]%) | Annual: $[X]
Anomalies: [X] flagged ([critical] critical, [warning] warnings, [info] info)
Assumptions: [list any assumptions made]
```

If any critical anomalies were found, call them out explicitly.

## Calculation Definitions

These are non-negotiable — the output must use exactly these definitions:

| Metric | Formula | Denominator |
|--------|---------|-------------|
| **Loss-to-Lease (LTL)** | Market Rent - In-Place Rent | Per occupied unit (positive = under-rented) |
| **GPR** | Sum of market rents | All units (occupied + vacant) |
| **Current Billable** | Sum of in-place rents | Occupied units only |
| **Weighted Avg Rent/SF** | Total in-place rent / Total occupied SF | Occupied units only |
| **Occupancy** | Occupied unit count / Total unit count | All units |
| **Avg In-Place Rent** | Sum of in-place rents / Occupied count | Occupied units only (not all units) |
| **LTL %** | Total LTL / GPR of occupied units | Occupied units with both market and in-place > 0 |

**Why these matter:** The most common mistake in rent roll analysis is denominator confusion. GPR uses all units because it represents the property's total revenue potential. Current billable, average in-place rent, and weighted rent/SF use only occupied units because vacant units aren't generating revenue. Getting this wrong can materially misstate a property's financial position.

## Rules

- **Contractual concessions only.** Report concession amounts as stated in the rent roll. Do not calculate "effective rent" by subtracting concessions from in-place rent — that's a different analysis.
- **MTM = occupied.** A tenant on a month-to-month lease is still paying rent and occupying the unit. They count as occupied in all calculations.
- **Never guess ambiguous columns.** If a column name doesn't clearly map to a canonical field, ask the user. Silent misclassification of market vs. in-place rent will cascade through every calculation.
- **Document assumptions.** Every inference (status from tenant name, floor plan from beds/baths, one-time concession amortization) goes into the assumptions array and appears in the Excel output.

## References

- `references/column-mapping.md` — 100+ column name variations mapped to canonical fields, organized by PMS. Read this when mapping columns in Step 2.
- `scripts/generate_unit_mix.py` — Python script that generates the 3-sheet Excel workbook. Takes JSON via stdin or --input flag, outputs .xlsx. Requires openpyxl.
