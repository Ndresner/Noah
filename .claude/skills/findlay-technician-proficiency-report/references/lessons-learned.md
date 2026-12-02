# Lessons learned (read before editing the workbook or the scripts)

Every one of these was a real mismatch against the user's original example, found by
diffing against it directly -- not guessed. If you're modifying `scripts/`, preserve all
of these; if you're tempted to hand-edit the output workbook instead of the scripts, check
here first since the issue is probably already solved in the scripts.

## 1. ADP Position ID -> Tech No parsing

Every Position ID in the roster export is exactly 9 characters: a **3-character store
prefix** + a **6-digit tech number** (leading zeros dropped, matching how Qlik's
`RO_Detail.techno` field stores them). The correct parse is:
```python
tech_no = str(int(position_id[3:]))
```
**Do not assume a 4-character prefix.** An earlier version of this script stripped 4
characters, which happened to work for a few stores (Cadillac, Acura, Chevy Gmc Bullhead)
purely because their true tech numbers start with a redundant leading zero after the
3-char prefix -- but it silently truncated a real leading digit for other stores (Lexus
Spokane's `680024`, Toyota Spokane's `600020`, etc.), misclassifying real named
technicians as "unmapped/pooled" codes.

If you ever suspect this is wrong again, verify empirically per store rather than assuming:
for each division, try stripping 2/3/4/5 characters from each roster Position ID, convert
the remainder to `int()`, and see which strip length produces the most matches against
that division's actual Qlik `techno` set. Strip-3 was correct for all 34 stores when this
was checked exhaustively.

## 2. Sort order within each category

Technicians within a category (Service Technician, Express Technician, etc.) are sorted by
**Proficiency % (Sold Hours / Actual Hours) descending**, not by Sold Hours. This is easy to
get wrong because a sold-hours sort often *looks* plausible until you check the actual
ratio. The "EXCLUDED / POOLED CODES" block at the bottom of each store sheet is the one
exception -- that one *is* sorted by Sold Hours descending, since proficiency isn't a
meaningful concept for pooled/non-named codes (no actual_hours to divide by).

Tech Ranker's row-reference formulas depend on this same sort order lining up with the
actual row positions on each store sheet -- if you change the sort key in
`store_sheet_builder.py`, you must change it identically in `assemble_workbook.py`'s Tech
Ranker construction, or the two will point at mismatched rows.

## 3. Merged cells carry the fill, not every member cell

Several template rows only need `fill` set on the merge's anchor (top-left) cell --
Excel renders the whole merged range in that color once the range is actually merged via
`ws.merge_cells(...)`. Setting fill on only the anchor without merging leaves the rest of
the "band" white with no color; the reverse (filling every individual cell without merging)
works visually but doesn't match the template's actual XML structure. Places this matters:

- Title row (`A1:L1` on store sheets, `A1:T1` on Capacity) and subtitle row (`A2:...`)
- Store-sheet divider row between each category's GROUP SUBTOTAL and the next category:
  merge `A{row}:M{row}` and separately `O{row}:S{row}`, both filled navy -- **except** the
  very last category before TOTAL/AVERAGE, which gets a plain unmerged/unfilled blank row
  instead.
- Store-Wide What-If Scenario block: header merged `A:E` (no fill), "Metric"/"Value" row
  merged `A:D` (navy fill) + `E` separately (navy fill), each metric label row merged `A:D`.
- Capacity sheet: `A4:A5` ("Store", spans both header rows), `B4:I4` ("Stall-Based Capacity
  Calculation"), `J4:O4` ("Tech-Based Capacity Calculation"), `P4:T4` ("Dashboard
  Comparison"), plus `A1:T1` / `A2:T2` for title/subtitle.

## 4. Column N (the spacer between the two tables) must never be filled

On every store sheet, column N sits between the main proficiency table (A:M) and the
What-If table (O:S). It's meant to be permanently blank/unfilled so the two tables read as
visually separate. An earlier version filled N gold on GROUP SUBTOTAL rows and navy on the
TOTAL/AVERAGE row (to match B and C, which *should* carry those fills) -- this visually
bridged the two tables together. Never include `"N"` in the subtotal/total row fill-column
lists.

## 5. Border color on the Capacity sheet is light gray, not default black

Every header and data cell on the Capacity sheet uses `Side(style="thin", color="CCCCCC")`
-- a light gray. Using openpyxl's default thin border (which renders black) looks
noticeably "harder"/darker than the original and was flagged as looking wrong even after
the borders were structurally correct otherwise.

## 6. Capacity sheet number formats

Every dollar column needs explicit `\$#,##0` (or `\$#,##0.00` for ELR specifically), and
percent columns need `0.0%` -- `set_cell()` defaults to `General` if you forget to pass
`number_format`, which is easy to miss across ~20 columns. Cross-check the full column list
against `references/workbook-structure.md` if adding new columns.

## 7. "Current Store Proficiency %" on each store's What-If block

This must match the exact same population and rules as row 2 of the Proficiency sheet --
i.e. `qualifies_for_prof_subset()` in `style_helpers.py`: only Service Technician, Express
Technician, Service Team Leader, Shop Foreman, **and** excluding outlier records (Shop
Foreman/Service Team Leader at or below 20% proficiency, Service/Express Technician at or
below 2%). This is a computed Python value baked into the cell, not a live formula --
because outlier exclusion is per-technician, it can't be expressed as a simple
range-SUM formula the way the rest of the sheet is. If the underlying data changes, this
cell needs a full rebuild, same as the Proficiency sheet itself.

Earlier, simpler versions of this cell (that got superseded by the above) were: (a) a
straight reference to the TOTAL/AVERAGE row (wrong -- includes Detailer/Body Shop/Tinter),
then (b) a SUM of just the Tech-Ranker-eligible category subtotal rows with no outlier
exclusion (closer, but still not matching the Proficiency sheet's methodology). Only (c),
the current per-technician filtered calculation, is correct.

## 8. Capacity is pay-period based, not monthly

The original script compared a *monthly* potential (26 open days / 22 worked days) against
an "Actual Monthly Gross" typed in from the P&L and carried forward unchanged from the prior
workbook. That mixed a stale monthly P&L figure with this period's ELR and tech count, so
utilization didn't describe the period being reported. The user fixed it by hand in the
Sep 10-24, 2026 workbook ("Capacity Fixed"), and the scripts now match that version:
- Period dates live in Capacity B3:C3; day counts are `NETWORKDAYS.INTL` formulas off them
  (weekend code 11 = Mon-Sat open, 1 = Mon-Fri worked).
- Actual gross is the period's labor gross for the same population as the store sheet
  (named techs + pooled codes), as a live formula to the store sheet's TOTAL row K plus
  the pooled block's column E. `store_sheet_builder.py` returns `pooled_range` for this.
- Headers say "/Period" (not "/Month") on Capacity and Capacity Ranker.
- Capacity Ranker's sort uses the same numbers in Python (sold labor gross / tech potential
  gross with `DAYS_WORKED` from the period), so ranking and sheet values agree.

## 9. Store-sheet columns D and E widths

Column E was 10 wide, which fits "RO Count" in the main table but clips the bold "Labor
Gross" header in the EXCLUDED / POOLED CODES block, which reuses columns A:E. E is now 14
and D is 13 (header length + 3 padding, the CLAUDE.md width rule). Keep them there.

## 10. Showing which technician a What-If target belongs to

The user asked for the technician's name to highlight when they click a yellow Target
Proficiency cell (column P). A click can't trigger anything in a plain .xlsx -- that needs a
VBA SelectionChange macro (.xlsm, "Enable Content", no Excel Online/mobile), and
`CELL("row")` tricks only refresh on recalc, not on click. The no-macro solution used
instead: store sheets freeze panes at `C5` so Tech No + Name stay on screen next to column P
while scrolling right, and the conditional format highlights Tech No + Name (A:B, yellow
fill + bold) as soon as a target is typed in P. Don't switch the workbook to .xlsm.

## 11. Capacity Tech Count = named technicians only

Tech Count used to be `len(named + unmapped)`, so every pooled RO code (MULT, 999, 9999,
77777, ...) added a phantom "technician" to the tech-based capacity -- inflating potential
gross and understating Tech Utilization, and prompting GMs to ask why their headcount looked
high. It now counts named roster technicians only (all categories). Pooled codes' production
stays in ELR, GP Retention % and Actual Period Labor Gross, because that work really was
produced in the shop.

## 12. Per-employee tech-number overrides

The strip-3 parse (#1) is right for every store, but individual ADP Position IDs can still
carry a different number than the one the store dispatches ROs to in the DMS (Honda Flagstaff
`HHU001175` -> RO tech `175`, Oct 2026). The symptom: a full-time tech shows zero sold hours
while an unmatched code at the same store carries a tech-sized workload in the EXCLUDED /
POOLED CODES block. Fix it with an entry in `TECH_NO_OVERRIDES` in `build_data.py` (keyed by
Position ID), only once the user confirms it -- not by changing the parse rule. Each period, after the
build, compare every zero-sold named tech against the unmatched codes at that store (one-digit
edit, transposition, dropped leading digit) and ask the user about any plausible pairs.

### Pending tech-number checks (clear once confirmed fixed)
- **Nov 9-23, 2026 run:** GMC Prescott Position ID for Christopher Callahan parses to 1806, but
  Oct 25-Nov 8 ROs were dispatched to 1808 (114 sold hrs). The store is correcting it in the DMS during
  the Nov 9-23 pay period, so that period may still be split between 1806 and 1808. Check both codes;
  do NOT add a permanent override (the fix is on the store side). Remove this note once 1808 stops
  carrying hours.


## 13. Capacity is technicians only (Nov 2026)

GMC Prescott showed 92% Stall Utilization on 15 stalls because its body shop (3 techs, 2
painters, 4 helpers, ~38% of store labor gross) was counted in actual gross, Tech Count and
the blended ELR/GP%, while Total Stalls is service bays only (true for every store, per the
user). Detailers and Tinters were also counted as 10-flag-hr/day techs at every store, inflating
tech capacity. The user approved restricting Capacity to Service Technician, Express Technician,
Service Team Leader and Shop Foreman (PROF_CATEGORIES) for Tech Count, ELR, GP% and Actual
Period Labor Gross alike, plus pooled codes' production (not headcount). Column P links to the
technician GROUP SUBTOTAL rows + pooled block instead of the TOTAL row, so it no longer ties to
the store TOTAL row or the full Qlik labor gross -- reconcile it to Qlik minus Body Shop /
Detailer / Tinter gross instead. Store sheets, Proficiency and Tech Ranker are unchanged.


## 14. Open items from the Sep 10-24, 2026 review (not yet in the scripts)

Carried over from a September session's notes. Check each one at the start of every rebuild
and raise it with the user until it is resolved.

- **ELR includes pooled codes (decision needed).** Capacity "ELR (Blended)" (col D) includes
  labor sale from the pooled codes (MULT, 99, 1000, etc.), which carry dollars but ~0 sold
  hours, so ELR is inflated. Sep 10-24, 2026: Audi Reno $231.70 blended vs $215.18 named techs
  only, ~8% overstated Stall/Tech-Based potential gross. Ask whether ELR should use named techs
  only before building. Section 13 keeps pooled codes' production in Capacity, so this still
  applies.
- **Per-tech What-If floor.** Additional Sold Hours should be floored at 0 per tech
  (`MAX(0,G*P-D)`). `store_sheet_builder.py` still writes `G*P-D`, so techs above target show
  negative hours that reduce the total. These were fixed by hand in the Sep 10-24 workbook.
- **Store-wide What-If population.** The STORE-WIDE WHAT-IF block's additional hours and gross
  $/hr should use the same population as Current Store Proficiency % (section 7: Service /
  Express / STL / Shop Foreman, outliers excluded), not the TOTAL row. The script still
  references the TOTAL row (`G{tot_r}`, `D{tot_r}`).
- Capacity Tech Count = named technicians only: done (sections 11 and 13).

## 15. Conditional-format fills, ARGB alpha and header heights (Nov 2026)

`recalc.py` changed: it used to replace the workbook with LibreOffice's re-saved copy (which
silently normalized styles); it now writes only recalculated values back into the openpyxl file.
That exposed three openpyxl defaults that LibreOffice had been papering over:
- **CF fills.** openpyxl's `PatternFill("solid", fgColor=X)` in a `FormulaRule` writes a dxf with
  only `fgColor`. Excel paints a conditional-format background from `bgColor`, so the green /
  yellow / red status fills disappeared (only the colored text showed). All CF rules now use
  `cf_fill()` in `style_helpers.py`, which sets both `fgColor` and `bgColor`. Never pass `fill()`
  to a `FormulaRule`.
- **Alpha.** A 6-digit hex becomes `00RRGGBB` (alpha 0). Every color now goes through `argb()`
  to write `FFRRGGBB` (fonts, fills, CF, borders, tab colors).
- **Wrapped header rows** on the summary tabs had no explicit height; LibreOffice used to auto-fit
  them, Excel won't. Set explicitly: row 4 = 27 on Proficiency / Proficiency Ranker / Tech Ranker,
  40 on Capacity row 5 and Capacity Ranker row 4 (store sheets already set row 4 = 40).
- Capacity B3:C3 dates use `m/d/yyyy`.
To check a build against a prior workbook, compare store sheets by row type (tech row, GROUP
SUBTOTAL, band, TOTAL, What-If, pooled block), not by row number -- tech counts shift rows.

## 16. Non-technician pooled codes (Nov 2026)

Pooled codes' production counts toward Capacity (#13), but some pools aren't technician work.
Honda North code 3000 is the detailer pool (~250-300 sold hrs, ~$25K gross per period) and was
inflating its Tech Utilization (86.1% -> 77.3% once excluded, Oct 25-Nov 8). Confirmed non-tech
pools live in `NON_TECH_POOLED_CODES` in `style_helpers.py` (store sheet name -> {code: label}).
They stay in the store sheet's EXCLUDED / POOLED CODES block, labeled "<label> -- not in
Capacity" in column F, are dropped from Capacity's ELR / GP% / gross, and Capacity column P
subtracts their row (`...+SUM(E{pool})-E{row}`). Add a code only after the store confirms it.
Reconcile column P to: Qlik labor gross - Body Shop/Detailer/Tinter gross - non-tech pooled codes.
Unconfirmed lookalikes as of Nov 2026: Honda Henderson 3000, Honda Flagstaff 3001.
