# Toyota Warranty Policies 7.1–7.4 – labor rate (summary)

Source: Toyota Warranty Policy 7.1, 7.2, 7.3 (7/24) and 7.4 (1/26) PDFs, plus the Electronic Labor Rate Request Worksheet (Rev. 10-26), received Nov 2026 via Tyler Hughes (Toyota Flagstaff). Dealer-confidential manufacturer documents – summary and short quotes only; originals are not stored in the repo.

## Options (7.3 / 7.4)
- **Option A – CPI program:** automatic annual increase by calendar-year CPI-U, 2% minimum, initial 3-year term. Enrollment via the CPI Labor Rate Dealer Participation Agreement (check renewal / opt-out terms). Toyota Flagstaff: enrolled after its 2023 manual submission; 2026 is the last year of the term (per Tyler).
- **Option B – Effective labor rate:** worksheet + competitive market survey (nearest 4 dealers: 2 import, 2 domestic, none affiliated).

## Option B mechanics (7.4)
- Region sets the start date (an RO open date before the notice). From it, the dealer records the first 30 qualified Toyota customer-pay ROs in numeric order and "shall not bypass or omit any qualified RO." All ROs in the range (any make, any pay type) go in the packet.
- Customer-pay ROs within the most recent 120 days. Hours = hours billed to the customer, not flag time.
- ELR = net qualified labor $ / qualified hours. Discounts on an RO are allocated proportionally to all customer-paid labor and parts, then reduce the qualified labor.
- Once per rolling 12 months; requesting a start date and not completing (or declining the offer) can block a new request for 12 months (7.3). Rate capped at the Current Retail Labor Rate on the request form (7.3). Not eligible on WAS Tier 2/3; audit within 6 months can block (7.4, "unless prohibited by state law").
- Chargeback if a later inspection finds the warranty rate above the effective retail rate (7.2, 7.4).

## Non-qualified repairs (7.4 table) – highlights
- Excluded: scheduled maintenance per Toyota SMG (oil, filters, fluid services, spark plugs, ToyotaCare services), DIO accessories, cosmetic, sublet body/glass, undocumented diagnosis, extended warranty / third-party (whole RO), goodwill, hybrid battery fan/cooling service, inspections, outside-influence cleaning, non-genuine/used parts, tire work, non-Toyota vehicles, personalization, wear items (bulbs, fuses, other belts, wipers); internal, employee/family, rental, other-dealer/body-shop customers.
- Included exceptions: **alignments (no condition)**, brake pads/rotors, timing/alternator/serpentine belts, documented diagnosis (warning lights, squeak/rattle/leak), keys/fobs, radio/nav data patches, calibrations, damage-related mechanical repairs, rodent-damage repairs, TPMS (unless tied to recent tire work), clutch. "All other services are to be included."
- State law: 7.1 (flat-rate manual "except as required by State Law"); 7.4 limitations "unless prohibited by state law."

## Findlay Toyota stores – rate status (service manager replies, Nov 30, 2026)
| Store | Current rate effective | CPI (Option A) | Next increase (Toyota: once per rolling 12 months) |
|---|---|---|---|
| Toyota Flagstaff (AZ) | 11/19/2026 (final CPI increase) | term ended with this increase; can file Option B manually | new rate effective no earlier than ~11/19/2027 if the 12 months run from the last increase – confirm with Region whether a CPI step counts; the 120-day RO window and start-date request can start earlier |
| Toyota Spokane (WA) | April 2026 (manual Option B) | not enrolled (left CPI; increases only 1–3%) | ~April 2027; Ron Passmore files manually each year and got +$13 to +$23 per year for the last three years |
| Toyota Henderson (NV) | 12/8/2025 | CPI term 11/8/2022–11/8/2025; a statutory filing would cancel CPI (Armatus); DSPM checking renewal terms | 12/8/2026 if not on CPI |
| Toyota Prescott (AZ) | pending reply | pending | |

## What-if: Toyota Henderson Option B vs. 2.7% CPI (Dec 1, 2026)
`scripts/toyota_74_whatif.py`, Qlik CP lines Aug 3 – Nov 30, 2026 (120 days), customer pay = CTC + CTCM (assumed; CTCS/CTAC/CTSC/CTCP/CNON unconfirmed – adding them changes little), Toyota vehicles only, first 30 qualified ROs from every possible start date (101 tested).
- Current warranty rate (Qlik W lines) $197.71; with 2.7% CPI **$203.05** (≈ +$105K/yr on ~19,700 warranty hrs).
- Option B 30-RO ELR: best $194.94 (Aug 3 start), median $166.48, latest $136.78, low $128.76. **No start date beats the CPI rate**; most would cut the rate.
- Why: qualified repair lines run $194.62/hr, but alignments (~3,500 CP hrs at $117.79) and batteries ($138.45) count under Toyota 7.4 and pull the average down. Even excluding alignments the blend is ~$187.5.
- Verdict: stay on CPI this year. Option B only competes if alignment and battery pricing move toward the door rate.

### Same store, Nevada statutory method (Dec 1, 2026)
`scripts/history_vs_dealeruplift.py` NV rules: 100 sequential qualifying CP ROs (or 90 days) within 180 days (Jun 3 – Nov 30, 2026), Toyota vehicles only, repair + diagnosis + batteries; alignments only on ROs with another repair; brakes, maintenance, tires excluded. 4,805 windows tested.
- Best window $205.37 (ROs opened Aug 1–5) – +$2.32 over the CPI rate ($203.05), ≈ +$151K/yr vs. today, ≈ +$46K/yr vs. CPI.
- Median $188.60, latest $166.88, low $163.22 – most windows fall below both today's rate and CPI.
- Caveats: Nevada's statute has no method, and Kia and Ford refuse sample-based NV filings; Toyota's stance is unknown. A statutory request may also conflict with the CPI participation agreement (terms not reviewed). Parts markup in the best labor window ≈ 86%.

### CPI enrollment and statutory filings (Dec 3, 2026)
Per Armatus (relayed by Noah): filing a statutory submission automatically cancels the store's Toyota CPI (Option A) enrollment, and the statutory rate replaces the CPI rate. No need to opt out first. Not confirmed from the CPI participation agreement itself.
