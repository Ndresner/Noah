# SWAT (Statutory Warranty Analysis Tool) – vendor format and in-house design notes

Source: DealerUplift "Statutory_Warranty_Analysis_Tool_Findlay_Cadillac_Labor_R5_11-20-2026.xlsx" (SWAT recap email, Nov 20, 2026). Structure only – the workbook itself (customer names, VINs, RO lines) is not stored here. Formulas were not readable through the connector; logic below was rebuilt from values and reconciles to their totals.

## What the vendor workbook contains
| Sheet | Content |
|---|---|
| Audit | Inputs (warranty labor rate, high-hours threshold 4 hrs, door rate), tier summary, category summary, uplift; line grid of the chosen "best range" |
| Door Rate | Same layout keyed to the door rate (blank in this file) |
| Summary | Tier + category tables only |
| WhatIf | Per-line or per-category overrides (ELR to door rate, hours override, sale override, recategorize), recalculated tiers/categories/uplift, change log |
| Advisor | Per advisor ID: hours, low/high/average ELR – actual and after what-if |
| Qualified Parts | Parts on qualifying ROs: op code, part no./description, cost, sale, markup, category |

Line grid fields: RO (split "C" tickets keep suffix), date, advisor, pay type (CP + employee), qualifying-RO counter, op code/description, parts flag (+ parts / x labor-only), repair category, audit comment, hours, pre-discount sale and ELR, discount, post-discount sale and ELR, Impact.

## Calculations
- ELR = total labor sale / total hours (hour-weighted), pre- and post-discount.
- **Impact (leave-one-out):** overall post-discount ELR minus the ELR with that line (or tier/category) removed. Positive = line lifts the rate.
- **Tiers:** lines above / between / below warranty rate ±$2, each split ≤4 hrs and >4 hrs.
- **Categories:** Diagnosis, Battery, TPMS, Mechanical, Mechanical + Body, Fluid (part of repair), Alignment, Hose, Bulb, Belt, O2 sensor, Misc – hours, % hours, pre/post ELR, op count, Impact.
- **Uplift:** (post-discount ELR − current warranty rate) × monthly warranty hours × 12. Monthly warranty hours is a hidden input.
- Cadillac example (aggregate): current WLR $213.38; best window Aug 6 – Sep 30, 2026, 130 qualifying ROs / 150 lines / 317.7 hrs; ELR $214.47 pre-discount, $205.83 post-discount (discounts −$2.7K) – i.e., below the current warranty rate. The vendor what-if ($976K/yr) assumes ~39 lines repriced to the $285 door rate and TPMS/battery hours cut; recap actions: battery labor to 0.6 hr at same price, split TPMS mount/balance from sensor R&R at door rate, hold door rate, stop end-of-ticket discounts, watch $185 fleet mix; new data pull 2/10/27.

## Gaps in the vendor tool
- No technician, labor-type or discount-type breakdowns.
- Only the chosen window is shown – no candidate windows, no excluded ROs or exclusion reasons.
- What-if results are presented next to actuals; easy to mistake the scenario for the achievable rate.

## In-house version (design)
Built on the Qlik line pull and `scripts/history_vs_dealeruplift.py` (which already does exclusions, state rules and 100-RO/90-day window search):
1. Window scan: every candidate window with ELR / markup, best, median, latest (exists).
2. For the best and latest windows: line grid with category, pre/post-discount ELR, Impact (leave-one-out), tier vs warranty rate and vs door rate.
3. Behavior flags: below-door-rate lines, discounted lines, advisor rate overrides, low-hour flat pricing (battery, TPMS, alignment), fleet/discount rates on CP lines, tech pay vs. sold hours (needs pay data).
4. Breakdowns by advisor, technician, op code, category, discount type.
5. Excluded ROs with reasons (policy, third party, employee, non-franchise make, state exclusions).
6. What-if kept on a separate tab with a change log; uplift shown actual vs scenario.
7. Tracking: monthly post-discount CP ELR after changes start (the "measurement clock").
