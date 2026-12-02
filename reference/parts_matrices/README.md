# Parts Pricing Matrices

CDK **"Price Breaks by Source"** exports for each store. These are the inputs to the `parts-matrix-audit` skill (`.claude/skills/parts-matrix-audit/`) and the `parts-matrix-peer-comparison` skill (`.claude/skills/parts-matrix-peer-comparison/`).

`manifest.json` lists, for each store:
- the current file,
- its Qlik `Division`,
- the customer-pay price field,
- confirmed matrix labor types,
- the main repair source (`main_repair_source`: the source whose cost-based rule is the store's main OEM repair matrix; used by the peer comparison),
- any notes, and
- the version history.

## Layout

```
reference/parts_matrices/
  manifest.json
  <store_slug>/
    YYYY-MM-DD_price_breaks_by_source.xlsx   # raw export as received (date = date received)
    YYYY-MM-DD_matrix.json                   # parsed by parse_matrix.py
    YYYY-MM-DD_source_descriptions.xlsx      # optional
```

## Current files (Nov 2026)

| Store | Qlik Division | CP price field | Received | Notes |
|---|---|---|---|---|
| Toyota Prescott | TOYOTA PRESCOTT | PRICE6 | 2026-11-04 | Matrix labor type CPT. Main repair source 100 |
| Toyota Flagstaff | TOYOTA FLAGSTAFF | PRICE6 | 2026-11-05 | Matrix labor type CPT. Main repair source 101 |
| Toyota Henderson | TOYOTA HENDERSON | **PRICE10** | 2026-11-05 | Matrix labor type CTC. Main repair source 100. Source 200 has a LIST rule only |
| Toyota Spokane | TOYOTA SPOKANE | PRICE6 | 2026-11-05 | Matrix labor type CP. Main repair source 110. Sources 140–145 price off PRICE7 (not in Qlik), so they are untested |
| Hyundai Prescott | HYUNDAI PRESCOTT | PRICE6 | 2026-11-05 | Matrix labor type CPH. One cost rule on all priced sources; change live week of 2026-07-27 |
| Subaru St. George | SUBARU ST GEORGE | PRICE6 | 2026-11-09 | Matrix labor types CS, CSQ, CTPMS. Source 200 = list + markup; 203 untestable (stored PRICE6) |
| Chevrolet Las Vegas | CHEVY LV | **PRICE10** | 2026-11-05 | Matrix labor type CP. Change went live 2026-02-02 |
| Lincoln | LINCOLN | **PRICE10** | 2026-11-24 | Matrix labor types CP, CPM. Main repair source 100. 700 menu source sells at list despite cost-plus rule |
| Audi Henderson | AUDI HENDERSON | PRICE6 | 2026-12-01 | Matrix labor types CA, CAO, CAM, CL, CLM. Main repair source 100 (Lamborghini 200). Has price codes (ULT + OSPC): CA/CL = PRICE6 matrix, CAO/CAM = list +5%, CLM = list. 300 = cost + $100 flat |

## Adding a newer version

1. **Save the new export** as `<store_slug>/<date received>_price_breaks_by_source.xlsx`. Never overwrite an older file; old versions are the only record of what the matrix used to be. That record mattered for Chevy LV, where there was no copy of the pre-change matrix.
2. **Parse it:**
   ```bash
   python3 -I .claude/skills/parts-matrix-audit/scripts/parse_matrix.py --matrix <file> [--sources <descriptions>] --out <store_slug>/<date>_matrix.json
   ```
   Read any warnings.
3. **Diff it against the previous parsed JSON.** Note which sources and bands changed and record that in the store's `notes`.
4. **Update `manifest.json`:**
   - set `current_*` and `received` to the new file;
   - append the new file to `history`.

These are internal pricing policies. Keep this repo private. Never store cost or sales output (workbooks, results JSON) here; that stays in the scratchpad.

## Optional: labor-type price codes (ULT + OSPC)

Some stores also send the CDK **ULT** (labor type report: each labor type's parts pricing code) and **OSPC** (parts / repair-order price codes by source). Save them dated next to the matrix:

```
<store_slug>/YYYY-MM-DD_labor_types_ULT.xlsx
<store_slug>/YYYY-MM-DD_price_codes_OSPC.pdf      # usually a scan - transcribe to:
<store_slug>/YYYY-MM-DD_price_codes.json          # same shape as audi_henderson/2026-12-02_price_codes.json
<store_slug>/YYYY-MM-DD_labor_type_codes.json     # output of scripts/price_codes.py
```

Add `price_codes`, `labor_types_ult`, `labor_type_codes` and `cp_price_codes` to the store's manifest entry. When present, the audit tests each labor type against its own code instead of assuming every CP type uses the matrix.
