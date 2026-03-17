# Rent Roll Analyzer

A Claude Code skill that takes any-format rent roll (Excel, CSV, PDF, or pasted data) and produces a professional underwriting-grade unit mix Excel workbook with three sheets: Unit Mix Summary, Rent Roll Detail, and Anomalies. Built for CRE analysts who are tired of manually normalizing messy property management exports.

## Install

```bash
# Clone the repo
git clone https://github.com/yourusername/rent-roll-analyzer.git ~/Code/rent-roll-analyzer

# Symlink into Claude Code skills
ln -s ~/Code/rent-roll-analyzer ~/.claude/skills/rent-roll-analyzer

# Install Python dependency
pip install openpyxl
```

## Requirements

- Python 3.8+
- [openpyxl](https://openpyxl.readthedocs.io/) (the only dependency)
- Claude Code with skill support

## Usage

Drop a rent roll file into your conversation with Claude:

> "Analyze this rent roll and create a unit mix"

Or paste rent roll data directly. The skill handles:
- **Excel** (.xlsx/.xls) — any PMS export format
- **CSV** — comma, tab, or pipe delimited
- **PDF** — tabular rent roll extractions
- **Pasted data** — tab-separated or space-aligned

### Supported Property Management Systems

Column mappings are included for:
- **MRI Software** (prioritized — most common format)
- **Yardi**
- **RealPage**
- **Entrata**
- **AppFolio**
- **Generic broker formats**

### Output

A 3-sheet Excel workbook:

| Sheet | Contents |
|-------|----------|
| **Unit Mix Summary** | Floor plan groupings, avg rents, LTL, occupancy, GPR, current billable |
| **Rent Roll Detail** | One row per unit with calculated fields (LTL, rent/SF, days to expiry, MTM flag) |
| **Anomalies** | Rent outliers, expired leases, concentration risk, data quality flags |

Professional styling: dark headers, freeze panes, currency/percentage formatting, print-ready landscape layout.

## Calculation Definitions

| Metric | Formula | Notes |
|--------|---------|-------|
| **Loss-to-Lease** | Market Rent - In-Place Rent | Per unit. Positive = under-rented. |
| **GPR** | Sum of all market rents | All units (occupied + vacant) |
| **Current Billable** | Sum of in-place rents | Occupied units only |
| **Weighted Avg Rent/SF** | Total IP rent / Total occupied SF | Occupied units only |
| **Occupancy** | Occupied count / Total count | All units in denominator |
| **Avg In-Place Rent** | Sum of IP rents / Occupied count | Occupied count in denominator (not all units) |
| **LTL %** | Total LTL / Occupied GPR | Occupied units with both market and IP > 0 |

## JSON Schema

The Python script (`scripts/generate_unit_mix.py`) accepts this JSON structure via stdin or `--input`:

```json
{
  "property": {
    "name": "Magnolia Villas",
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
  "anomalies": [
    {
      "unit_number": "205",
      "floor_plan": "2BR/2BA",
      "type": "rent_outlier",
      "message": "In-place rent of $1,800 is 22% above floor plan average of $1,475",
      "severity": "warning"
    }
  ],
  "assumptions": [
    "Status inferred from tenant name (no status column in source)",
    "Floor plan constructed from Beds/Baths columns"
  ]
}
```

## Script Usage

```bash
# From stdin
echo '{"property": {...}, "units": [...]}' | python3 scripts/generate_unit_mix.py -o output.xlsx

# From file
python3 scripts/generate_unit_mix.py --input data.json --output output.xlsx
```

The script prints a JSON summary to stdout with property-wide metrics (total units, occupancy, GPR, current billable, LTL, anomaly count).

## License

MIT
