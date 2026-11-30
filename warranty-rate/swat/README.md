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

## Other SWAT variants (reviewed Nov 30, 2026: 11 recaps Jan–Nov 2026)
Labor (Cadillac, VW Henderson, VW St George, Audi Henderson, Jaguar Reno), parts (Hyundai Prescott, Honda Spokane, Mazda, Chrysler Post Falls, Chevrolet, Jag/LR Reno), both (Audi Reno Tahoe). "R#" = round (re-pull count) for that store's project.

**Parts SWAT** – sheets Audit, WhatIf, Advisor, Matrix.
- Lines: part no./description, category, unit cost, qty, cost, pre/post-discount sale and markup, discount, Impact, advisor, pay type, core flag.
- Markup = sum(sale) / sum(cost) − 1, cost-weighted, pre and post discount. Compared with the current warranty markup.
- Tiers: current warranty multiplier ±0.02 (above / between / below), each split at a $500 "expensive part" threshold (parts version of the labor >4 hr split).
- Categories: mechanical, fluid/filter (part of repair), belts, water pump, hose, spark plug, O2 sensor, battery, brakes, bulb, tire, engine/transmission assembly, key fob, wiper, misc.
- Uplift = (post-discount markup − current warranty markup) × monthly warranty parts cost × 12 (hidden input). Example: Hyundai Prescott best range 70.25% vs 90.90% current.
- Pay types in scope included CP, CPH, employee and (Chevrolet) fleet.

**Labor grid** (VW Henderson) – rate rises with sold hours: 1.0 hr = door rate ($204.87); 0.3 hr 1.05x, 1.2–1.5 hr 1.09x, 2–2.5 hr 1.12x, 3 hr 1.16x, 4–4.5 hr 1.17x, 5 hr 1.18x (peaks ~6 hr). What-if applies the grid to repair lines (diag, bulbs, TPMS left alone; discounts kept). Result: post-discount ELR $187.46 → $209.10 vs $191.80 WLR. Grids in place at Audi Henderson, VW Henderson, VW St George; planned Audi Reno Tahoe (mechanical only).

**Parts matrix what-if** – Matrix tab of cost bands (low, high, markup %); top tiers may be List+ (applied as a list-price multiplier override). Workflow: load current matrix → tag lines hitting / not hitting matrix → set aside buckets (possible fleet, fluids/filters/batteries, transmissions) → apply sample matrix to the rest. Outputs: new markup, warranty $/yr, CP $/yr, advisor markup before/after. Examples: Chevrolet 76.85% → 89.93% (warranty +$297K, CP +$295K/yr); LR Reno 68.8% → 103–124% depending on matrix.

**Recurring recommendations**
- Discounting: cut it, use discount codes rather than editing sale amounts, watch it doesn't offset matrix gains.
- Diagnostic fees billed flat below the grid (e.g., $99.95–$150) are the biggest single labor drag.
- Alignments (bill at door rate when sold with a repair), older-vehicle rates, extended-warranty work below door rate, battery pricing.
- Hold door rate; stop advisor rate adjustments; code service-contract repairs so they can be excluded.
- Parts: put mechanical parts on the matrix, assign the matrix to every source, List+ for engines/transmissions/axles; vendor prefers Cost+ matrices.
- Follow-up: measurement restart date after changes (30–100 days), monthly CP ELR check-ins, dated re-pull, buffer for supplemental-RO requests.
- Method notes: some data sets are built on factory rules rather than state rules; options are shown net of vendor fees; targets set from brand peers; financial statement used to verify uplift.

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
8. Parts mode: cost-weighted markup, ±0.02 multiplier tiers with a $500 expensive-part split, categories, Impact.
9. Matrix engine (Cost+ and List+ tiers, excluded buckets, "not hitting matrix" tag) – reuse `.claude/skills/parts-matrix-audit/` logic.
10. Labor grid engine (rate by sold-hour band) for what-ifs.
11. Uplift shown for warranty and customer pay, and net of any vendor fee; door-rate and WLR panels side by side; advisor before/after.
