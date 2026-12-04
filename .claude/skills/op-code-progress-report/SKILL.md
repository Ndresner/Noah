---
name: op-code-progress-report
description: Build Findlay's Op Code Progress Report - each store's closing % on the four op code services (Alignment, Balance, Brake Flush, Fuel Service) for the current month (mid-month check-in or month-end) vs the prior month, with the Store Ranker (ranks, point changes, benchmark/group colors) and the Gross Impact tab (estimated gross gained or lost from the rate changes, month and annualized), plus the group email. Use when the user asks for the op code progress report, op code check-in, op code month-end, alignment/balance/brake flush/fuel closing % vs last month, or "how are the stores doing on op codes since the GM meeting". Do not hand-build it; run the bundled script.
---

# Op Code Progress Report

First sent Nov 17, 2026 (Nov 1–16 vs Oct, 87 recipients: GMs, service and parts managers, corporate on CC). Month-end Nov 2026 vs Oct built Dec 4, 2026. Output: `Op Code Progress Report - <period> vs <prior>.xlsx` (4 tabs: Store Ranker, Gross Impact, Data, Method) + a 2-page PDF (Store Ranker, Gross Impact).

## Inputs

1. **Last report's workbook** = the style template (layout, fonts, rich-text rank arrows, legend, footnotes). Get it from Noah's Sent Items (search subject "Op Code Progress Report", save the .xlsx attachment with `read_resource ...?as=file`). The script reads only styles and store display names from it.
2. **Qlik pulls** (Closed Repair Orders `c3efc739-b063-47dd-a4d3-d1c4cac07ad0`), `qlik_clear_selections` first. One table, dimension `Division` (34 rows incl. INEOS), for the current period and for the prior month:
   - CP ROs: `{<[PayType.PayType]={'C'},Year={'2026'},Month={'Nov'}>}[RO Count - OpCodeReport]`
   - Services: same set on `[ALIGNMENT Count]`, `[BALANCE Count]`, `[BRAKE FLUSH Count]`, `[FUEL SERVICE Count]`
   - Mid-month: add a close-date bound on `[RO_Header.closedate]` (not yet tested here; check the field's display format with `qlik_get_field_values` first, or search on the number as the Qlik tool notes describe); check `Date(Max([RO_Header.closedate]))` to state data-through.
   - Re-pull the prior month too and confirm it matches the last report's Data tab.
3. **Brake flush gross per service** (standalone brake-fluid lines, Jan–Sep 2026): dimension `Division`,
   - `Sum({<[PayType.PayType]={'C'},Year={'2026'},Month={"<=9"},[RO_Header.flagExcludeOpCodeReport]={0},[RO_Detail.BRAKEFLUSH_flag]={1},[RO_Detail.opcodedescription]-={"*MILE*","*MONTH*","*K SERVICE*","*000*","*MAINTENANCE*"}>} RO_Detail.laborgross+RO_Detail.partsgross)`
   - `Count(` same set ` distinct %RO_Detail)`
   - These values don't change month to month while the basis stays Jan–Sep 2026; reuse them from the previous run's input JSON if it's in the scratchpad.
4. Alignment / Balance / Fuel gross per service come from `day2-deck/build/prof/op_raw.txt` (Day 2 deck basis, committed). Don't re-pull them.

## Input JSON

```json
{"cur_label": "Nov 2026", "prior_label": "Oct 2026",
 "period_text": "Nov 2026 (full month, closed Nov 1–30)", "full_month": true, "cur_col": "November",
 "data_label": "Nov 2026", "through_text": "Full month of November closings (Qlik loaded through Dec 3).",
 "caveat": "November is the full month of closings; avg month and yearly assume the November rates hold. ...",
 "method_source": "Source: Qlik Closed Repair Orders (c3efc739), pulled Dec 4, 2026. ...",
 "cur":   [["ACURA", cp_ros, align, bal, brake, fuel], ...34 rows, Division names],
 "prior": [["ACURA", ...], ...],
 "bf_sa": [["ACURA", standalone_gross, standalone_lines], ...33 rows, no INEOS]}
```

Mid-month: `full_month: false`, `cur_col: "Nov MTD"`, `period_text: "Nov 2026 MTD (closed Nov 1–16)"`, `data_label: "Nov 2026 MTD (1–16)"` (gross column 2 becomes "Month Pace").

## Build

```bash
python3 -I .claude/skills/op-code-progress-report/scripts/build.py "<last report>.xlsx" input.json "<out>.xlsx"
```

Then `recalc.py` on the output (Data tab has the only formulas). PDF: copy the workbook, delete the Data and Method sheets, `soffice --headless --convert-to pdf`. Render both pages and look at them. The script also writes `<out>_facts.json` with the email numbers (stores improved, group % start→end, annual lift by service, top gains, top rank moves, biggest drops, top/bottom stores by $).

`--validate` with an input JSON built from the last report's own Data tab rebuilds that report and diffs every rank, point change and dollar (Dec 4, 2026 against the Nov 1–16 report: 0 diffs).

## Method (matches the Nov 17 report)

- Closing % = service count ÷ CP RO Total (op code report basis), PayType C, by close month.
- Ranks: Excel RANK on **exact** rates (not the truncated display), ties share a rank. Alignment out of 34 (INEOS in). Not-called-for stores excluded from that service's rank: Balance (Audi Henderson, Audi Reno) out of 32, Fuel (Volvo, Audi Henderson, VW Henderson, Audi Reno) out of 30. Rank move = prior rank − current rank.
- % shown truncated to 0.1%. Point change = shown current − shown prior ("flat" when 0).
- Colors: benchmark (15 / 15 / 10 / 7.5%) and the current group average, 4-way legend; gray = not called for.
- Gross impact = (current rate − prior rate, exact) × current CP ROs × store gross per service. Gross per service = store's Jan–Sep 2026 labor + parts gross per service; group average when fewer than 30 sold; capped at 2x the group average. Brake flush uses standalone brake-fluid lines (packages flagged as brake flush carry the whole package's gross). INEOS and not-called services excluded.
- Yearly = impact × annual CP ROs (Jan–Sep 2026 × 12/9) ÷ current CP ROs. Avg month / month pace = yearly ÷ 12.

## Email

Reply-all to the previous Op Code Progress Report email (keeps the 87-person list; the Outlook draft tool caps at 50 recipients and can't attach files), attach the .xlsx and PDF. Structure of the Nov 17 email: intro + what the two tabs show; headline (gross so far, month, annual); one block per service: "**X of N stores improved | a% to b% | Potential annual lift: $Y**", biggest percentage gains (3), biggest ranking improvements (3, list 4 on a tie); (month-end, Dec 4 2026, Noah) a **Top 5 Overall Improvement** block after the headline: top 5 stores by total gross impact for the month (Gross Impact tab, `stores_up` in the facts JSON), each with the month $, the annualized $ and what drove it (services up / biggest service $); note that gross figures are estimates from gross per service; thanks; "**Keep the momentum going. Every visit, every time.**" Store names with periods in email ("Hyundai St. George"). Positive callouts only by store; leave declines unnamed unless Noah asks.

Never commit the workbook, PDF or input/facts JSON.
