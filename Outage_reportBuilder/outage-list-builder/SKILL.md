---
name: outage-list-builder
description: "Convert a StatusPage-style incident/outage JSON export into a formatted Excel (.xlsx) list. Use whenever the user has a JSON file of incidents/outages (fields like id, name, impact, created_at, resolved_at, components[]) and wants a spreadsheet summarizing them. Produces columns: DateTime, Month, Year, Incident ID, Outage summary, componentName, Outage type, Outage duration. Triggers: 'outage list', 'incidents to excel', 'statuspage json to spreadsheet', 'summarize outages'."
---

# Outage List Builder

Turns a StatusPage incidents JSON export into a clean, filterable Excel list.

## When to use
The user has a JSON file (array of incident objects) and wants a spreadsheet of outages.
Each incident may contain: `id`, `name`, `impact`, `created_at`, `resolved_at`, and `components[].name`.

## Output columns
| Column | Source |
|---|---|
| DateTime | incident `created_at` |
| Month | month name derived from `created_at` |
| Year | year derived from `created_at` |
| Incident ID | incident `id` |
| Outage summary | incident `name` |
| componentName | joined `components[].name` (separated by `; `) |
| Outage type | incident `impact` (critical / major / minor / maintenance / none) |
| Outage duration | `resolved_at` − `created_at`, formatted as `d h m` |

The sheet has a styled header, frozen top row, auto-filter, and wrapped text.

## How to run
```bash
pip install openpyxl --break-system-packages   # if not already installed
python scripts/outage_to_excel.py <input.json> [output.xlsx]
```
If the output path is omitted, it writes `<input>_list.xlsx` next to the input.

The script accepts either a top-level JSON array, or an object with an `incidents`
or `data` array, or a single incident object.

## Notes
- Incidents whose `created_at` equals `resolved_at` show a duration of `0m`.
- Missing fields are handled gracefully (left blank or defaulted to `none`).
- If the target .xlsx is open in Excel, saving will fail with a permission error —
  close it or write to a new filename.
