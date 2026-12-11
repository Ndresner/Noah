# CLAUDE.md

This file is auto-loaded by Claude Code at the start of every session in this repo. It gives context on Findlay Automotive Group Fixed Ops reporting work — read this before starting any task in this repo.

## Who this is for

Noah, Fixed Operations analytics/reporting at Findlay Automotive Group (34-store dealership group: NV, AZ, ID, WA). Builds recurring and ad hoc Excel/PDF reports pulling from Qlik Cloud.

## Saving work — always merge to main (standing approval from Noah, Dec 2 2026)

Every new session starts from `main`; anything left on a session branch is invisible to later sessions. So:

- **At the start of a session**, `git fetch origin main` and merge it into the session branch if the branch is behind (long-running sessions fall behind and miss newer reference files, e.g. `reference/contacts.json`).
- **At the end of every task that commits anything** (skills, reference files, CLAUDE.md, scripts), push the session branch, open a pull request to `main` and **merge it without asking** — Noah has approved automatic merges. Use `gh api` REST: `POST repos/ndresner/noah/pulls`, then `PUT repos/ndresner/noah/pulls/<n>/merge` with `merge_method: merge`.
- If the PR has conflicts, merge `origin/main` into the session branch, resolve (keep both sides' content; for JSON, merge the keys), re-run any affected script checks, push, then merge the PR.
- Never commit what the rules below exclude (workbooks with pay/PII/cost detail, results JSON, ADP outputs) — merging doesn't change what may be committed.
- Tell Noah in one line that the work was merged to main (with the PR link).

## Data sources

- Qlik Cloud: `findlayauto.us.qlikcloud.com` (via Qlik MCP connector)
- Primary Qlik apps:
  - Closed Repair Orders — `c3efc739-b063-47dd-a4d3-d1c4cac07ad0`
  - Profit & Loss — `bc30d66f-4564-4df0-89a7-368f2c9a931e`
  - Fixed Ops Accounting TB — `e077f027`
  - Productivity — `948ab4f4`
- Store crosswalk: `reference/stores.json` — one row per ADP company code with Qlik logon, display name, state, Qlik CompanyName, ADP location and ADP payroll name. Shared by all skills; update it (only there) when a store opens, closes or changes code. `adp_payroll_name` values are verbatim from ADP, typos included ("Hyundal Prescott", "Hyundai Sg. George", "Lincoln " with trailing space) — intentional, pay-vs-gross tab names depend on them; don't "fix" them.
- Store contacts: `reference/contacts.json` — GM, Service Manager, Parts Manager, Business Manager, Controller (name, email, phone) plus parts extension and address, one row per store keyed by ADP company code. **Always take names and email addresses from this file when drafting an email — never guess the address format.** Confirmed current as of Nov 19, 2026 (the `as_of` dates are just the source tabs' labels). Read any `note` on an entry before relying on it. When Noah sends an updated contacts workbook, rebuild with `python3 -I tools/contacts/build_contacts.py "<workbook>" reference/stores.json reference/contacts.json --confirmed <date>`, review the diff and commit — don't hand-edit. Never commit the workbook itself (its Payroll tab is out of scope).
- Other people Noah emails: `reference/people.json` — name, email, title (with source/date), company, internal flag, usual topics for frequent correspondents not in contacts.json (corporate: Tommy Rayl, Brett Malmgren, payroll, marketing, IT; vendors: Dealer Uplift/Armatus, Dealerwing, Uber, etc.). Check contacts.json first, then this file, when resolving a recipient; if neither has the person, look them up in Outlook — never guess an address. Built from a sampled mailbox sweep on Nov 25, 2026; titles marked `directory` can be stale.
- Some reports use non-Qlik sources: ADP exports, RO Detail exports, Tech Pay Master file, vendor pricing spreadsheets.
- ADP: pull with the CLI `tools/adp/adp_cli.py` (skill `.claude/skills/adp-pull/`) — same layout as the manual exports. Credentials are env secrets only; outputs contain pay/PII, scratchpad only, never commit.

## Qlik MCP rules — always follow

- Run `qlik_clear_selections` first, every time.
- Filter stores by `Division`, never `Store` (Store carries company-code suffixes).
- Year/Month need quoted text in set analysis: `Year={'2026'}`, `Month={'Jun'}`.
- `qlik_create_data_object` caps at 50 rows — use `qlik_get_chart_data` with offset pagination for larger pulls.
- Auth failures on first attempt are normal — retry once immediately, don't stop.
- P&L app: `Statement={'GM'}` persists as a default selection and can't be cleared — this is harmless, ignore it.
- Keep P&L calls to ≤3 measures per request or expression errors follow.
- P&L sign convention: Sales (S) negative, Cost (C)/Expense (E) positive. Gross = −(S+C). Net = Gross − E.
- VIN retention/gain-loss logic: P()-based set analysis needs Division hardcoded per store — 34 separate calls, no exceptions (P() doesn't inherit dimensional row context).

## Excel build rules — always follow

- Run `recalc.py` as the final step on every `.xlsx` build. No exceptions.
- Never reload-and-resave with openpyxl after recalc — it strips cached formula values. If you need to patch something post-recalc (e.g. column widths), edit `sheetN.xml` directly via zipfile/ElementTree.
- Column width audits: skip merged multi-column rows, add +3 padding, enforce min-width floors on short-text columns (e.g. Status = 16).

## PDF build rules

- Reportlab renders Δ, ×, → as blank glyphs. Use plain ASCII substitutes instead.
- Ledger build scripts live in `/home/claude/ledger/` and reset each session — rerun the full pipeline from scratch each month, don't assume state persists.

## Active reports — key specs

**Technician Proficiency Workbook** (36 sheets, all 34 stores)
Structure: Proficiency → Proficiency Ranker → Tech Ranker → Capacity → Capacity Ranker → 34 store sheets. Proficiency is the default active sheet.
Tab colors: Proficiency/Capacity = gold `FFC9A04B`; store sheets = navy.
Proficiency/Proficiency Ranker filter: Service Technician, Express Technician, Service Team Leader, Shop Foreman only. Exclude outliers: STL/Shop Foreman ≤20%, Service/Express Tech ≤2% proficiency.
Tech Ranker excludes Body Shop, Detailer.
Proficiency thresholds: ≥100% Above Target (green) · 85–99.99% On Target (yellow) · <85% Under Target (red). Colors: green `C6EFCE/006100`, yellow `FFEB9C/9C6500`, red `FFC7CE/9C0006`.
Capacity Status uses same colors but inverted logic: Above Target = yellow (overcapacity warning, not an achievement).
GP% thresholds: ≥80% green, 75–79.99% yellow, <75% red.
Store sheet category order: Service Tech → Express Tech → STL/Shop Foreman → Body Shop → Detailer/Detail Manager → Tinter → Unmapped, with grey band rows (`D9D9D9`) between groups and gold "GROUP SUBTOTAL" rows.
Tech Ranker column widths (A–N): 10.71, 22, 14.14, 20, 22, 16.86, 15.57, 16, 13, 13, 16.43, 18.29, 10, 12.
Capacity methodology (combined pool, no Main/Express split, pay period only — dates in Capacity B3:C3):
- Stall-Based = Stalls × 12 hrs/day × ELR × Mon–Sat days in period × GP Retention %
- Tech-Based = Techs × 10 flag hrs/day × ELR × Mon–Fri days in period × GP Retention %
- Actual Period Labor Gross = live link to each store sheet (TOTAL row Labor Gross + pooled codes); only Total Stalls carries forward.
Capacity cell M5 header text: "Days Worked/ Period" (space before Period is intentional, don't "fix" it).
Skill: `.claude/skills/findlay-technician-proficiency-report/` — always use it. Historical reference: `Technician_Proficiency_Workbook_BUILD_SPEC.md` (Aug 2026 rebuild spec — data pulls, categorization, per-sheet layouts, 34-store tables). The skill and its lessons-learned supersede it wherever they differ (e.g. pay-period Capacity, named-tech counts, What-If floors).

**Service Customer Gain/Loss Report**
TTM vs prior TTM. Source: Closed ROs, PayType C+W, totalsale>0, VIN-level. 3 sheets: Summary, Monthly Trend, Pay Type Split.
Known caveat: CP + Warranty net changes won't sum exactly to combined net (VIN dedup).

**Fixed Ops Findlay Ledger** (5-page PDF)
Pages 1–2: P&L ledger, 34-store MoM/YoY/YTD with Gross vs Expense lever attribution.
Pages 3–5: Driver Analysis (Pay Type Gross, GP% decomposition w/ Volume/Rate effect, headcount).

**Technician Pay Rate Audit**
Source: RO Detail export + Tech Pay Master (not Qlik).
Rules: SC=A rows → Sold Hours × Hourly Rate. Blank SC → Skill-A % × Sold Amount.
Flat-fee exceptions: PPM, SMOG/SMOGU. Negative ISP credit lines flagged separately.
4 sheets: Technician Summary, Technician Rates, Original Data, Variance Detail (Python-filtered, not FILTER spill).

**Monthly Alignment Benchmark Report**
3 tabs: Monthly, Yearly (YTD), Raw Data. Store column width 32, Arial. Benchmark = 15%. CF: green ≥15%, yellow 10–15%, red ≤10%.

**GL Account 74074 Audit**
Shop supplies credit-only account; flags incorrect debit postings. Store Summary + 11 per-store detail tabs, sorted by $ mischarged.

**Parts & Service Pay vs Gross Report** (Earnings - Parts and Service Employees - Gross Adjusted)
Skill: `.claude/skills/fixed-ops-pay-vs-gross-report/` — always use it (script + Qlik pull spec). ADP pay vs group, plus Qlik gross/workload layer: pay % of dept gross, gross per employee, ROs or sold hrs per employee, Service Advisor gross per RO and ROs/day, ±20% outlier colors. Hire cutoff = last day worked in the pay period. Contains employee pay — never commit the workbook or Qlik JSON.

**Parts Pricing vs. Matrix Audit** (any store / brand)
Skill: `.claude/skills/parts-matrix-audit/` — always use it. Inputs: CDK "Price Breaks by Source" matrix export (source names optional; Qlik `Source.description` has them). Tests customer-pay part lines (Closed Parts Tickets) against the matrix — or, when the store sends ULT + OSPC, against each labor type's own parts price code. Part lines carry no labor type, so they are matched to Closed RO labor lines by parts cost/sale (scripts/match_parts_to_labor.py), which keeps mixed ROs in the test. Confirm labor-type roles (matrix / list / reimbursed / package) with the user before testing. Matrix exports on file: `reference/parts_matrices/` (see `manifest.json`; Toyota Prescott/Flagstaff/Henderson/Spokane, Chevrolet LV, Hyundai Prescott, Subaru St George, Lincoln, Audi Henderson) — add new versions dated, never overwrite. Contains store cost/pricing — never commit the workbook or results JSON.

**Parts Pricing Peer Comparison** (optional, same-brand stores)
Skill: `.claude/skills/parts-matrix-peer-comparison/` — use only when asked to compare a store's parts pricing to sister stores ("are we too expensive?", "what would lowering the matrix cost?"). Single-store matrix checks stay in the audit skill. Prices the target's repair basket through each peer's main repair matrix, break-even scenarios (midpoint / match each peer, added ROs needed), repair penetration and job tickets by op-code category. Needs `matrix_labor_types` and `main_repair_source` per store in the matrix manifest (confirm with the user if missing). Reference: Toyota Prescott vs Flagstaff/Henderson/Spokane, Aug–Oct 2026. Never commit the workbook or results JSON.

**One-Line Customer Pay RO Report** (any store)
Skill: `.claude/skills/one-line-cp-ro-report/` — always use it. Share of CP visits with exactly one CP labor line, by advisor / technician / month, the single op code, maintenance attach on repair visits, CP sold on warranty / recall / factory-paid maintenance visits, and gross opportunity. Original + "C" split tickets are merged into one visit (essential — split tickets hold much of the CP work on warranty visits). Last 3 full closed months; tech names from the ADP tech export. Reference: Subaru St George Aug–Oct 2026 (GM Curtis Whitehead). Names advisors/techs — never commit the workbook or results JSON.

**Technician Work Distribution ("gravy work") Report** (any store)
Skill: `.claude/skills/tech-work-distribution-report/` — always use it. Is easy-money work (menu jobs paying 1+ flag hr: maintenance, oil changes, alignments, brakes, batteries, fluids, CPO) spread fairly within each tech group, and is low-rate work landing on high-cost techs? Tech labor cost per flag hr comes from Qlik `RO_Detail.laborcost`, so no ADP pay data is needed. Includes labor GP% by job group, advisor dispatch, and an A/B/C scenario for what reassigning work is worth: dispatch is cost-neutral unless it changes hours by tech or fills freed time with new repair work. Per-store op-code configs: `references/store_configs.json`. Reference runs: Subaru St George Aug–Oct 2026 (SM Billy Russell), Land Rover LV Sep–Nov 2026 (SM Matthew Stanley). Names techs with pay rates. Never commit the workbook or results JSON.

**Fixed Ops Gross Profit Records** (monthly xlsx + 3-page PDF + recognition email)
Skill: `.claude/skills/fixed-ops-gross-records-report/` — always use it. Each store's month of Service / Parts / Combined gross ranked against its all-time monthly history (Jan 2021+) from Accting TB, dimension `Store`. Needs last month's workbook (its Data tab is the history). Re-pull current-year months and apply post-close restatements. Never commit outputs.

**Net Profit Ranker — Net to Gross tab** (monthly; Fixed, Service, Parts files)
Skill: `.claude/skills/net-profit-ranker-net-to-gross/` — always use it. The user supplies the three Net Profit Ranker workbooks; the skill pulls Service/Parts gross from the P&L app (`Dept` field, `Line Desc` = 'Total Departmental Gross Profit' / 'Net Profit Or Loss', sign flipped), reconciles net to the workbook, and adds a "Net to Gross" tab styled from the Total tab. "Fixed" = Service + Parts only (not whole store, no Body Shop). Includes the distribution email template. Never commit the workbooks or Qlik JSON.

**Service Policy (71034) Employee & Advisor RO Audit** (monthly)
Skill: `.claude/skills/fixed-ops-71034-policy-audit/` — always use it (one-call Qlik Concat pull + build script). Closed ROs on each store's 71034 policy labor type (config/policy_labor_types.json) matched to the ADP Active/Leave list: advisor = customer, cust # = same-store CDK employee ID, employee-name matches (Confirmed/Likely/Review/Low), plus the credit reclass pattern (policy parts charged, policy labor credited; net-$0 ROs called out) and cross-type offsets (credit on a different labor type, 2nd Qlik call). 6 tabs: Summary, Flagged ROs, Policy Offsets, Cross-Type Offsets, Not in 71034 Scope, Method & Limits. Contains employee names/IDs — never commit the workbook, Qlik file or QA JSON.

**Op Code Progress Report** (mid-month check-in or month-end, vs prior month)
Skill: `.claude/skills/op-code-progress-report/` — always use it. Alignment / Balance / Brake Flush / Fuel closing % by store vs last month (Store Ranker with ranks, point changes, benchmark colors) and the Gross Impact tab (gross from the rate changes, month + annualized, at Day 2 gross per service; brake flush on standalone brake-fluid lines). Last report's workbook (from Sent Items) is the style template. Sent to the 87-person GM/manager list as a reply-all. Reference runs: Nov 1–16 (sent Nov 17, 2026), Nov month-end (Dec 4, 2026). Never commit outputs.

**Day 2 Fixed Ops Deck (Oct 29, 2026 GM & Service Manager meeting)**
Project lives in `day2-deck/`. Read `day2-deck/CLAUDE.md` first: it holds the meeting context, basis rules, house style and open decisions. Review-round decks (`Changes - ... (round N).pptx`, `decks/v1 - house style/`) were left on branch `claude/serene-mendel-6jr9ef` as an archive.

**Parts Counter Pay Plan Examples** (reference, ad hoc)
Terms of 11 signed parts counter pay plans (top 10 parts-gross stores; Chevrolet LV has two), no names: `reference/parts_counter_pay_plans/plans.json` (read its README). Use when someone asks how parts counter / parts staff are paid across the group or wants example pay plans. Rebuild the 3-tab workbook (Plan Comparison with estimates at a benchmark store's volume, Pay Structures, Plan Documents) with `tools/pay_plans/build_parts_counter_pay_plans.py`, then recalc. Confirm plans are still current before reusing; never add employee names; never commit the workbook.

**Warranty Labor Rate / Parts Markup – in-house submissions** (project, in progress)
Project lives in `warranty-rate/`. Read `warranty-rate/README.md` first: goal (replace the DealerUplift/Armatus vendor), state statutes (`statutes/`), OEM procedure summaries (`oem_policies/`), per-store labor types (`config/store_labor_types.json`), build scripts and findings. Workbooks, CSVs and Qlik JSON contain customer/RO detail — scratchpad only, never commit.

**Findlay Cadillac Warranty Labor Rate Resubmission Tracker** (Dec 2026 - Feb 10, 2027 Armatus re-pull)
Script `warranty-rate/scripts/cadillac_elr_tracker.py` + `warranty-rate/config/cadillac_elr_tracker.json`; read the Cadillac section of `warranty-rate/README.md` first. Tracks the Nov 20 SWAT plan (battery 0.6 hr / $171, TPMS sensor line at $285, hold $285 door rate, no end-of-ticket discounts) on closed ROs since 12/1/2026, with exceptions by advisor. Qlik labor sale is pre-discount - the scorecard estimates post-discount. Workbook names advisors - never commit it.

**Other builds on file:** SWE (Service Website Effectiveness) Analysis, Used Tire Disposal Cost Analysis, Used Oil Reimbursement Comparison, Voice AI Deployment Tracker, Opcode Legend Reformatter, Pay Plan Calculator, Work Type Mix Report, Honda Henderson/Honda North Productivity Reports, BOB Stats Summary formatting.

## Full narrative reference

See `Findlay_FixedOps_Reports_Reference.md` in this repo for complete methodology notes, caveats, and historical detail on every report above — this file is the condensed/instruction version for quick session loading.

## Email drafting format — always follow

When drafting emails for Noah, use a clean, easy-to-scan layout:

- Keep the subject line separate from the body when providing one.
- Greeting on its own line, followed by a blank line.
- Short paragraphs with a blank line between them.
- Bullets for multiple items, questions, or action points — concise, one per line.
- Numbered list when items have a clear order or need to be answered individually.
- Don't turn a simple message into a list; use paragraphs when they read more naturally.
- Blank line before and after any list.
- End with a brief closing ("Thanks," or "Best,") on its own line.
- Signature: emails returned as text in chat get no name or signature (Outlook adds it when Noah pastes into a new message). Drafts created in Outlook through the Microsoft 365 connector do NOT get his Outlook signature, so append `reference/email_signature.html` verbatim after the closing on every new Outlook draft (body as HTML). Replies/forwards: skip it unless Noah asks. Update that file if his title or numbers change (copied from his sent mail, Nov 19, 2026).
- Professional, natural, conversational tone. Return in plain text with spacing that pastes cleanly into an email.
