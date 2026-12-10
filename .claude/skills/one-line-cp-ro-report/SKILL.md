---
name: one-line-cp-ro-report
description: Build the One-Line Customer Pay RO report for a Findlay store - share of customer-pay visits with exactly one CP labor line, by advisor, technician and month, what the single line was, maintenance sold on repair visits, customer-pay work sold on warranty/recall/factory-maintenance visits, and the gross opportunity - from Qlik Closed Repair Orders, with original + "C" split tickets merged into one visit. Use when a GM or manager asks for one-line ROs, one-line customer pay, single-line repair orders, upsell / MPI / menu recommendation follow-through by advisor or technician, maintenance attach on repair visits, or customer pay sold on warranty or recall visits. Do not hand-build it; run the bundled scripts.
---

# One-Line Customer Pay RO Report

Answers: **are advisors and technicians recommending work from the multi-point inspection and the time-and-mileage menu, or just doing what the customer asked for?**

A **one-line CP visit** is a closed visit with exactly one customer-pay line that has labor charged. For example, a customer asks for an oil change and that's all that's sold.

Reference run: Subaru St George, Aug–Oct 2026 (requested by GM Curtis Whitehead):
- 1,900 CP visits, 1,107 one-line (58.3%), 82 "C" split tickets merged.
- A re-run of that period should reproduce these numbers.

## Inputs

1. **Store.** The Qlik `Division` value, e.g. `SUBARU ST GEORGE`. Look it up with `qlik_search_field_values`.
2. **Period.** Default to the last 3 **full closed months**. Never include the current partial month; the user corrected this in the reference run.
3. **Technician names.** Closed ROs only carry `RO_Detail.techno`. Names come from ADP:
   - the ADP "Tech Employee List / Tech Efficiency Report Data" export, or the `adp-pull` skill's `tech-hours`/`roster`;
   - tech number = Position ID characters 4–9 with leading zeros dropped (same rule as the proficiency report).
4. **Technician groups** (line vs. express/lube). ADP usually titles everyone "Service Technician", so infer the group from work mix and confirm with the user. Express techs have many ROs, few hours and mostly oil-change lines.

## Scripts

```bash
S=/home/user/Noah/.claude/skills/one-line-cp-ro-report/scripts
W=<scratchpad>/oneline_<store>
Q="python3 -I $S/qlik_queries.py --division '<DIV>' --start 2026-08-01 --end 2026-10-31"
```

- `qlik_queries.py` writes the Qlik arguments for each bundle. Pass `dimensions`/`measures`/`sort`/`limit` exactly as written. Each bundle prints a NOTE explaining how its output maps into results.json.
- `build_oneline_report.py --results $W/results.json --out "<Store> - One-Line Customer Pay ROs <Period>.xlsx"` builds the workbook and merges split tickets.
- `references/results_template.json` is the results.json schema.

## Step 1: Profile and confirm (RO app `c3efc739-b063-47dd-a4d3-d1c4cac07ad0`)

1. Run `qlik_clear_selections`, then run `profile`. Use `MaxClose` to confirm the data covers the period.
2. Confirm with the user:
   - **Customer-pay labor types.** All `PayType.PayType = 'C'` types count by default. If the user wants retail only, they may exclude CEXT (extended warranty), CSSC (service contract), CPPM (prepaid maintenance) and CSEMP (employee).
   - **Warranty groups:**
     - `--ws`: warranty repairs and recalls (Subaru WS, WR);
     - `--wsc`: service contract (WSC);
     - `--wsm`: factory-paid scheduled maintenance (Subaru WSM; Hyundai Complimentary Care is CCCE, a **C** pay type, so check);
     - `--pdi`: PDI types to exclude.
   - **Op-code groups:**
     - `--oil`: oil-change op codes;
     - `--repair`: repair/diagnostic op codes (INFO is often the catch-all for customer concerns);
     - `--maint`: maintenance op codes.

     The defaults are Subaru St George's. Other stores' op codes differ, so propose lists from `profile` and `ops`, then confirm.
   - **Retail-only CP with contract visits still reported** (Honda reference, Nov 2026): pass the non-retail C labor types (service contract / extended warranty / goodwill / employee) to `--cp-exclude`, and put the contract/ext-warranty/goodwill ones in `--wsc` too. They drop out of the one-line rate but show on Warranty Visits as their own group ("how often did we sell retail work on a Honda Care / extended-warranty claim"). The warranty-visit set is every W-pay labor type plus the `--wsc` types, minus `--pdi`.
   - Honda Henderson / Honda North, Aug-Oct 2026: oil `B1,OC,FA,FC`; repair `10,DIAG,GEN,GENERAL,CEL,LEAKDIAG,RFR,BAT,R134,R1234`; `--ws W`; `--wsm WSP` (Henderson) / `WSP,WM` (North, WM = Honda Care Maintenance); `--cp-exclude` Henderson `CHC,CHCC,CXC,CXW` with `--wsc CHC,CHCC,CXW` (CXC = employee; CHC/CHCC/CH = Honda Care, CXW = extended warranty, CGWW = goodwill, WSP = Honda Service Pass, WM = Honda Care Maintenance; all confirmed by Noah, Nov 30 2026), North `CH,CHC,CGWW,CEMP` with `--wsc CH,CHC,CGWW` (CEMP = employee). Neither store uses C split tickets.
   - Land Rover Las Vegas (Division `LR LV`), Sep-Nov 2026 (not yet confirmed by Noah): retail CP = CPL (Land Rover), CPLJ (Jaguar); `--cp-exclude CE,CEJ,CLDED,CJDED,CEMP` with `--wsc CE,CEJ,CLDED,CJDED` (CE/CEJ = extended warranty/service contract; CLDED/CJDED = op LOYAL, customer share of a goodwill offer; CEMP = employee); `--ws WL,WLJ`; no factory-paid maintenance type, so pass a dummy `--wsm ZZNONE --pdi ZZNONE`. Oil = LOF, LOFV8 plus the interval services (10K, 10.5K*, 16K*, 21K*, 32K*, 42K*, 48K*, 63K, 64K*, 80K ...). Repair = GENERAL, DIAG1/2, LEAKDIAG, MISC, SUSP, AC and the numbered system codes (2, 6, 10, 12, 19, 26, 44, 51, 57, 60, 64, 70, 74, 76, 80, 82, 84, 86, 88). No RECALL op code (recall counts are 0). Express = tech 1012 (oil-heavy). 4 C tickets only.

   - Toyota Prescott (Division `TOYOTA PRESCOTT`), Sep-Nov 2026 (labor-type meanings beyond CPT inferred from op descriptions, not yet confirmed by Noah): retail CP = CPT only; `--cp-exclude CTX,CPTC,CPTA,CPTE,CTXX,CTXO,CTFPS` (CTX = prepaid maintenance, op PPM10; CPTC = ToyotaCare; CPTA = new-vehicle accessories/tint; CPTE = employee; CTXX/CTXO = ext. warranty/service contract; CTFPS = ToyotaCare Boost contract sale). `--ws WT --wsc CTXX,CTXO --wsm CPTC,CTX --pdi ZZNONE` (PDI is IPDI, an I type). Oil = GREEN, GREEN4/6/8, RED, RED4/6/8, BLUE, YELLOW, PPM10, PPM5. Repair = DIAG* (DIAGDRIVE, DIAGELECT, DIAGENG, DIAGEXT, DIAGSUSP, DIAGBRAKE, DIAGCOOL, DIAGHVAC, DIAGINT, DIAGTRANS, DIAGFUEL), GR, GRR, GENERAL, INFO, FLAT, BULB, BAT, BATT, FBRAKES, RBRAKES, FBRAKE, BRAKEB, BRAKE, KEY, FOB. Maint = oil ops + GREENNOC, AFILTER/C/T, CFILTER, ALIGN, BALANCE, ROTATE, MB4, the BG* fluid services, TDRAIN, M0051-M0056, TUNE4/6/8, BELTS, SBELT, WIPER, WIPE, 05K-25KSYN. No RECALL op code: Toyota campaigns are `2?T*` codes (e.g. 26TA06R1), so swap `opcode={'RECALL'}` for `opcode={"2?T*"}` on WT in warranty_adv. Express techs (oil-heavy) = 2758, 2808, 8895, 8901, 8905, 8914, 8916, 8941; Mike Hixon (Service Director) in `rank_exclude`. No C split tickets. Result: 2,744 CP visits, 1,572 one-line (57.3%).
   - C-pay maintenance types (ToyotaCare CPTC, prepaid CTX, Hyundai CCCE) go in `--wsm`; `qlik_queries.py` adds `--wsm` types to the warranty-visit set alongside `--wsc` (Dec 2026 fix; before it, C-pay `--wsm` visits were missing from the warranty totals).

## Step 2: Pull the bundles

```bash
for b in advisor tech ops oil_addon repair_adv repair_tech warranty_adv warranty_tech warranty_median split_list; do
  eval $Q --bundle $b --out $W/$b.json
done
```

Rows with a null `Type` are parts-only CP lines, so ignore them.

## Step 3: Split tickets ("C" ROs). Do not skip this.

Many stores move part of a visit onto a companion RO ending in "C" (e.g. 290486 + 290486C). At Subaru St George it was mostly the customer-pay work sold on a warranty visit. Counted per ticket:
- the warranty visit looks like nothing was sold;
- the C ticket looks like a one-line RO.

Merging the tickets moved warranty-repair conversion from 38% to 46%.

1. `split_list`: list the C tickets. Also check for other suffixes with a dimension `=Right(RO_Detail.ronumber,1)`.
2. Save the C ticket numbers to `$W/c_list.json`, then run:
   ```bash
   eval $Q --bundle split_pairs --c-list $W/c_list.json --out $W/split_pairs.json
   ```
   - Original ROs are stored as **numbers**, so `qlik_select_values` can't select them as strings, and a set-analysis literal list would bloat every measure. That's why the bundle puts the list once into a calculated dimension.
   - Page through it with `qlik_get_chart_data`.
3. Put every row into `results.split_rows`, replacing NaN techs with "". The builder merges each pair into one visit:
   - lines from both tickets are combined;
   - the visit is credited to the original ticket's advisor and close month;
   - the (visit − ticket) difference is applied to every table.

   The mileage counts and the single-line op table stay per ticket.

## Step 4: results.json → workbook → recalc

- Fill in `results.json` per the template. Check that advisor names match across sections.
- Write plain-language op descriptions for `single_line_ops`.
- Optional: `extra_findings` (list of strings) and `definitions_extra` (list of `[label, text]` pairs - plain strings crash the builder).

```bash
python3 -I $S/build_oneline_report.py --results $W/results.json --out "$W/<Store> - One-Line Customer Pay ROs <Period>.xlsx"
python3 <xlsx-skill>/scripts/recalc.py "$W/<Store> - One-Line Customer Pay ROs <Period>.xlsx"   # status success, 0 errors
```

Never re-save with openpyxl after recalc.

**Tabs:**

| Tab | Shows |
|---|---|
| Summary | KPIs, auto findings, advisor chart |
| By Advisor | One-line rate, oil-change-only rate, average sale, mileage counts |
| Monthly Trend | One-line rate by month, with a chart |
| By Technician | One-line and oil-change-only rates |
| What Was the One Line | The single job on one-line visits |
| Repair Visits | Maintenance attach on repair visits, by advisor and technician |
| Warranty Visits | CP sold on warranty/recall/service-contract/factory-maintenance visits, plus an opportunity block |
| Opportunity | Oil-change add-on value, with editable inputs |
| Definitions | How each number was built, and the limitations |

Every people table (By Advisor, Monthly Trend, By Technician, Repair Visits, Warranty Visits) is sorted best to worst with a Rank and a Level column. Level = thirds of the ranked list (Top / Middle / Bottom tier, green / yellow / red), and the ranked rate cell is shaded to match. Technicians are ranked within their group. Not ranked (grey): low volume, `rank_exclude` names, pooled/house tech numbers.

**Don't commit** results.json or the workbook. They name advisors and technicians.

## Step 5: Deliver

- Clear selections.
- Send the workbook.
- Lead the reply with:
  1. the one-line rate and its trend;
  2. how many one-liners were oil changes;
  3. the advisor spread;
  4. repair-visit maintenance attach;
  5. warranty-visit CP rate;
  6. the gross opportunity.
- Offer the GM email. Include a "What's in the workbook" section and ask the user to confirm labor-type meanings before sending.

## Gotchas (from the reference run)

- **Other people's selections leak in.** The RO app is shared; another user's Division/PayType/opened-date selections showed up mid-run (Nov 2026) and changed Aggr-dimension results. Run every call in an alternate state: `qlik_clear_selections(stateName='oneline')` once, then pass `stateName='oneline'` to every `qlik_create_data_object`. Don't clear the default state; it isn't yours.
- **Technician names without ADP:** the Productivity app (`948ab4f4-bf9d-47d5-b5ba-6565499db705`) Headcounts table has `EmployeeID` (= ADP Position ID), `Employee_FullName` and `JobTitle`; filter `EmployeeID={"<code>*"}` and use JobTitle for the group. Pooled express tech numbers (Henderson 3000, North 2000) aren't in the roster.
- **`rank_exclude`** in results.json keeps warranty-only / internal advisor codes in the tables but out of the named best/worst call-outs. Best/worst also skip anyone with `min_ros_for_rating` or fewer visits.

- **Close-date set analysis needs M/D/YYYY:** `RO_Header.closedate={">=8/1/2026<=10/31/2026"}`. ISO dates return 0 silently.
- **Default selections can come back after an engine reset.** The RO app came back with `Year=2026` / `MonthName=Oct 2026`, and `MonthName` is not overridden by a Year/Month set. Clear selections and check the result's `selections` list is empty.
- **No line order in Qlik.** CDK line letters (A–Z) aren't in Qlik, and `RO_Detail.bookedtime` is the RO open time, not when the line was added. The report can say whether CP work was sold on a visit, but not whether it was added after the inspection.
- **Declined recommendations aren't in the RO data.** A one-line visit may have had recommendations that were declined. Suggest pairing with the store's MPI/menu tool export if the GM wants "not offered" vs. "declined."
- **Technician one-line rates follow dispatch.** Express techs do the oil changes, so compare technicians within their group.
- **Opportunity uses the median add-on, not the average.** The average roughly doubled the result at Subaru St George.
