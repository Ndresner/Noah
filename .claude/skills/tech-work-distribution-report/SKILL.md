---
name: tech-work-distribution-report
description: Build the Technician Work Distribution report for a Findlay store - is the easy-money / "gravy" work (maintenance packages, oil changes, alignments, brakes, batteries, fluid services, CPO) dispatched fairly across technicians, and is the low-rate work landing on the high-cost techs - with each tech's labor cost per flag hour, labor GP% by job group, advisor dispatch patterns and a scenario for what reassigning work is actually worth. From Qlik Closed Repair Orders. Use when a service manager or GM asks about gravy work, easy work, fair dispatch, a tech complaining others get the good jobs, whether high-paid techs are doing cheap maintenance work, technician cost of sale vs work mix, or maximizing labor GP% through dispatch. Do not hand-build it; run the bundled script.
---

# Technician Work Distribution ("who gets the gravy work")

Answers two questions:
1. **Fairness:** is the easy-money work (repeatable menu jobs that pay 1+ flag hour) spread fairly within each tech group?
2. **Cost of sale:** is the lower-rate work landing on the techs with the highest labor cost per flag hour, and what is that worth?

Reference runs:
- **Subaru St George, Aug–Oct 2026** (SM Billy Russell; fairness only, no cost layer). Line techs were even; express tech Matthias Larsen got 55% of the express group's easy hours. Billy confirmed the read on Nov 6.
- **Land Rover Las Vegas, Sep–Nov 2026** (SM Matthew Stanley; fairness + cost). 7,991 flagged hrs. Line techs within ±4.5 points of fair share. The four $49–52/hr techs got 34% of the line group's easy hours vs. 39% of its total hours. Oil changes (1.0 hr each, ~$76 labor sale) were the real low-GP work at 50% labor GP, and 48% of them went to line techs.

## The economics point. Make it every time.

With flat-rate pay, **store labor cost = Σ (each tech's flagged hours × their rate)**. It does not depend on which jobs each tech does. Moving maintenance from a $52 tech to a $30 tech raises GP% on *that line* (which is what the SM sees on the RO), but it moves department gross only if:
- **A.** the high-cost tech flags fewer hours. That saves (hours × rate gap), but the tech's pay drops by hours × rate, which is a retention risk;
- **C.** the freed time is filled with repair work the shop is currently *not getting*: waiting work, turned-away work, sublet.

If the freed time is filled with work another tech would have done anyway (**B**), nothing changes.

Check tech utilization in the latest Technician Proficiency workbook (Capacity tab) before claiming C. LR LV was 79%, below the 85–95% goal, so there was little waiting work. The Cost & Gross tab has the scenario calculator. Look for pricing/flag-time levers too: the LR LV oil change paid 1.0 hr against ~$76 of labor sale.

## Inputs

1. **Store** — Qlik `Division` (e.g. `LR LV`). Check `reference/stores.json`.
2. **Period** — last 3 full closed months. Never the current partial month.
3. **Tech names** — Qlik has only `RO_Detail.techno`. Get names from the latest Technician Proficiency workbook: Tech Ranker or the store sheet. It's in Noah's sent mail ("Technician Proficiency Report – <dates>"); read it with the M365 connector and grep the tech numbers. The ADP tech export or the `adp-pull` skill also works: tech # = Position ID digits with leading zeros dropped.
4. **Job groups / easy-money list and tech groups** — `references/store_configs.json` holds confirmed and proposed configs. For a new store:
   - propose a list from the op-code profile (step 1);
   - put the store's warranty labor types first (classed as Warranty whatever the op code);
   - confirm with Noah/the SM, or state it as a proposal in the report;
   - save the config.

## Steps (RO app `c3efc739-b063-47dd-a4d3-d1c4cac07ad0`)

`qlik_clear_selections` first. Base set `B` = `Division={'<DIV>'},RO_Header.closedate={">=M/D/YYYY<=M/D/YYYY"}` (M/D/YYYY dates; ISO returns 0). Add `RO_Detail.techno-={'MULT','999'}` on tech pulls.

1. **Profile.** Pull these, then propose categories and tech groups:
   - **techs:** dim `RO_Detail.techno`; measures `Sum soldhours`, line count (`soldhours>0`), `Sum laborsale`, `Sum laborcost`, `MaxClose`;
   - **op codes:** dim `RO_Detail.opcode`; hrs, lines, sale, cost, `Concat(distinct RO_Detail.labortype,'/')`, `MaxString(Left(RO_Detail.opcodedescription,45))`; top 90 by hrs;
   - **labor types:** dims `RO_Detail.labortype` × `PayType.PayType`; hrs, sale, cost. ISP-type internal lines are posted at cost (0% GP).

   Cost per hour = laborcost / soldhours on the tech's lines. It's the posted flat rate, steady month to month.
2. **Category dimension.** Build one calculated dimension, a nested `If()`: warranty labor types → each easy group (`Match(RO_Detail.opcode,...)`) → quick / low pay → diagnostic/repair (named ops `or IsNum(RO_Detail.opcode)` for CDK numeric repair codes) → 'All other'. LR LV maintenance rule: `IsNum(Left(op,1)) and Index(Upper(op),'K')>0`. Pull it once alone. Its hours must tie to the store total.
3. **Pulls** (page with `qlik_get_chart_data`, limit 100):
   - `tech_cat`: dims techno × category; Hrs, Lines, Sale, Cost;
   - `tech_month`: dims techno × `=Month(RO_Header.closedate)`; Hrs, EasyHrs, Sale, Cost. EasyHrs = `Sum({<B,…,RO_Detail.labortype-={warranty types}>} If(<easy op condition>, RO_Detail.soldhours))`;
   - `adv_tech`: dims `ServiceAdvisor.Name` × techno; Hrs, EasyHrs.
4. **Reconcile** each tech's category hours and month hours to the tech total from step 1 (tolerance 0.05).
5. **results.json.** Follow `references/results_template.json`: data, roster (`techs`: no → [name, ADP title, group]), config and all report text. Write the findings yourself from the numbers:
   - fairness by group;
   - high-cost tier share of easy hrs vs. share of hrs;
   - labor GP% by job group;
   - where the oil changes go;
   - what reassignment is worth (A/B/C);
   - month trends to watch.
6. **Build and recalc:**
   ```bash
   python3 -I .claude/skills/tech-work-distribution-report/scripts/build_report.py --results $W/results.json \
     --out "$W/<Store> - Technician Work Distribution <Mon-Mon YYYY>.xlsx"
   python3 /mnt/skills/public/xlsx/scripts/recalc.py "<file>" 90
   ```
   Never re-save it with openpyxl after recalc.

## Workbook

- **Summary:** findings; scorecard per tech showing cost/flag hr, total and easy hrs, % own hours easy, share vs. fair share (points, green <5 / yellow 5–10 / red 10+), labor GP% overall and on easy work, and oil changes; chart.
- **Cost & Gross:** labor economics by job group (ELR, cost/hr, GP%); line techs by cost tier; where the oil changes go; A/B/C scenario calculator (yellow inputs).
- **Job Mix:** hours by job group per tech, then as % of hours.
- **Monthly:** easy hrs, % and cost/hr by month.
- **Dispatch:** each advisor's easy hours by destination group; high-cost share of easy vs. share of hours.
- **Job Definitions** and **Methodology**.

## Rules

- Compare techs only within a group (line / express / used-car). Team leaders / foremen who mostly flag warranty are listed but not compared.
- The easy-money list is a proposal until the SM confirms it. Say so in the report and ask.
- Contains tech names, production and labor cost per hour. Keep the workbook and results.json in the scratchpad. **Never commit them.** Only op-code configs (no names) go in `store_configs.json`.
- Draft the SM email in Noah's format (CLAUDE.md), and take the address from `reference/contacts.json`. St George email pattern: how it was measured → what we found → questions that could explain it → what's in the workbook → limitations.
