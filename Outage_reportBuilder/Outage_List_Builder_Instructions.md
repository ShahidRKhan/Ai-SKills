# Outage List Builder — How to Use

This skill converts a StatusPage-style **incident/outage JSON export** into a clean,
filterable **Excel (.xlsx)** list.

## What it produces
A single sheet ("Outages") with these columns, one row per incident, sorted by date:

| Column | Where it comes from |
|---|---|
| DateTime | incident `created_at` |
| Month | month name from `created_at` |
| Year | year from `created_at` |
| Incident ID | incident `id` |
| Outage summary | incident `name` |
| componentName | all affected `components[].name`, joined with `; ` |
| Outage type | incident `impact` (critical / major / minor / maintenance / none) |
| Outage duration | `resolved_at` − `created_at`, shown as `d h m` |

The header is styled, the top row is frozen, an auto-filter is applied, and long text wraps.

## Installing the skill
1. Click **Save skill** on the `outage-list-builder.skill` file card.
2. Once installed, just ask in a new chat — e.g.
   *"Turn my incidents.json into an outage Excel list"* — and attach or point to the JSON.
   The skill triggers automatically on phrases like "outage list", "incidents to excel",
   or "statuspage json to spreadsheet".

## Running it manually
If you'd rather run the script directly:

```bash
pip install openpyxl --break-system-packages   # one-time, if needed
python scripts/outage_to_excel.py <input.json> [output.xlsx]
```

- `<input.json>` — your incidents export.
- `[output.xlsx]` — optional. If omitted, it writes `<input>_list.xlsx` next to the input.

Example:
```bash
python scripts/outage_to_excel.py Evolve_outages.json Evolve_outages_list.xlsx
```

## Accepted JSON shapes
- A top-level array of incident objects (the typical StatusPage export).
- An object containing an `incidents` or `data` array.
- A single incident object.

Missing fields are handled gracefully (left blank, or `none` for type).

## Tips & gotchas
- Incidents where `created_at` equals `resolved_at` will show a duration of `0m`.
- If the target `.xlsx` is **open in Excel**, saving fails with a permission error —
  close it first or write to a new filename.
- The script works on any JSON following the same field names, so you can reuse it
  across different StatusPage pages/exports.
