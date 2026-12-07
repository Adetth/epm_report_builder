# EPM Report Builder

Build **Oracle EPM Cloud Reports** from a GL Excel working paper, review and tweak every line, preview the result, download an **import-ready migration zip**, and tie the imported report back to the Excel.

Runs **entirely in your browser** (Python via PyScript / Pyodide). Your template report, metadata export and Excel are read in browser memory only — nothing is uploaded, and this repository contains no client data.

**Live app:** https://adetth.github.io/epm_report_builder/

---

## What you need

| File | Where it comes from |
|---|---|
| **Template report** (zip) | Tools → Migration → export a report that already has the columns, POV and styling you want (e.g. an existing PC Matrix report). The new report copies its look. |
| **Metadata export** (zip) | Application → Overview → Export Metadata (all dimensions, CSV). Used for member IDs and validity. |
| **GL working paper** (xlsx) | The Excel with Get_Balance-style rows: Company, Department, Location, Event, Project, Natural Account, MIS, Future + a label. |

## Two modes

- **Simple** (default): 1) add the 3 files, 2) pick the sheet, 3) untick lines you don't want, 4) name it and download. Columns, template and sheet layout are detected automatically.
- **Advanced**: switch at the top right. Every option: columns, rows to skip, entity overrides, editing filters and formulas, preview colours, tie-out, Settings.

## Steps (Advanced mode)

1. **Files** — load the three files, pick the sheet, click *Generate lines from sheet*.
2. **Lines** — every report line in one table: include/leave out, rename, bold, move up/down, delete, add data / formula / subtotal / blank lines. Click a line's definition to edit its filters (same syntax as the GL sheet) or formula (`#12-(#13+#14)`). Warnings show what to check.
3. **Preview** — the report as EPM will show it, with the Excel's numbers. *Design view* shows hidden/left-out lines and warnings.
4. **Export** — name, folder, title → *Check & download zip*. Import via Migration (test environment first).
5. **Tie-out** — load the imported report's Excel export; every line is compared with the Excel, and differences are explained where possible (e.g. "difference equals Morocco + Saudi").

Save your edits with **Save project** and reopen them later.

## How it works (rules learned on real reports)

- The report definition is base64 XML inside the migration file; rows are positional (`[3]+[5]`), styles are per row position, and an *impact reference* must list every member used.
- `%` → top member · `2230` → `D_2230` (prefixes C_, D_, P_, E_, M_, L_) · `4%` → `4000000` · `1%` (Event) → `E_1000` · `101%` → `M_101`.
- `~X` (exclude) → hidden rows: **total minus X** (several excluded dimensions → inclusion–exclusion).
- `X,…,~X` → X is removed (the GL exclusion wins). Parent + its own child in one list → child dropped (no double counting).
- Company `%` = **Total Entity** (nothing left out). If a pack's department lines exclude companies on another ledger (e.g. a SAR ledger), list them in Settings; use *Entity override* for a line that comes from such a ledger.
- Extra terms on a GL cell (`=-Get_Balance(…)-P73`) are carried into the report formula.
- Formulas are written out with `+` (Reports does not accept ranges).

## Limits (v0.1)

- One grid per report; the template must contain a bold total row, a hidden data row and a label formula row (any PC Matrix-style report does).
- Preview colours are preview-only; the exported report keeps the template's colours.
- Lines that pull from other sheets or use IF / multiplication / division are left out (listed in the Lines tab).
- Repeated column headers between blocks are not generated (add them in the designer if wanted).
- **Oracle does not document editing report files this way.** Import into a test environment under a new name and tie out before anyone uses the report.

## Run locally

```bash
python -m http.server 8000      # then open http://localhost:8000
```
Or use the engine directly in Python: `import report_engine` (see the docstring).

---
*Made by Adetth Raju*
