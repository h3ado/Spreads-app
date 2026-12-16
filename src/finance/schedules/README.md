# Finance schedules (`src/finance/schedules/`)

Finance › Build Model › **Schedules ▸** opens the app's menu (Univer 1.6.3's ribbon dropdowns have
no submenus) of four guided blocks. Each writes plain formulas with named blue inputs as ONE undo
step, on a new sheet or at a cell, on a new or existing timeline, and can be **linked into a
three-statement model** (`findModelTargets`, with or without debt; the schedule then uses the
model's timeline and rewrites the model's forecast cells to read it — the model's own
roll-forwards are unchanged, so it still balances). Dialogs: `ui/ScheduleDialogs.tsx` (lazy),
shared pieces `ui/parts.tsx`. Plumbing: `common.ts` (`writeSchedule`, `previewOf`, `rewriteRow`).
No resource: the state is the cells and names.

| Schedule | File | Names | Model link |
| --- | --- | --- | --- |
| Depreciation | `depreciation.ts` | `Dep_<Asset>_Cost/_InService/_Life/_Salvage/_Method/_Factor/_Convention`, `Dep_Depreciation`, `Dep_Additions`, `Dep_NBV`, `Dep_Check` | Schedules Capex ← additions, Depreciation ← depreciation (replaces) |
| Leases | `leases.ts` | `Lease_Rate/_PeriodRate/_Start/_Term/_Advance/_IDC/_Incentives`, `Lease_Liability0`, `Lease_ROU0`, `Lease_Payments`, `Lease_Interest`, `Lease_Liability`, `Lease_Current`, `Lease_NonCurrent`, `Lease_ROU`, `Lease_Amortisation`, `Lease_Cost`, `Lease_Check` | adds ROU to Capex and its amortisation to Depreciation, the liability to Drawdowns, principal to Repayments, interest to Interest expense (needs the debt rows) |
| Deferred revenue | `deferred-revenue.ts` | `DefRev_<Contract>_Amount/_Billed/_Start/_End/_Method`, `DefRev_Billings`, `DefRev_Recognised`, `DefRev_Balance`, `DefRev_Check` | IS Revenue ← recognised revenue |
| Cap table | `cap-table.ts` | `Cap_<Note>_Amount/_Cap/_Discount/_Rate/_Issued`, `Cap_Dates`, `Cap_Investments`, `Cap_Price`, `Cap_Shares`, `Cap_Exit`, `Cap_PPS`, `Cap_Check`, `Cap_Check_Ownership` | Assumptions Share issuance ← round investments by date + SAFE/note cash by issue date |

## Depreciation

Methods SL, DB (declining balance by a factor, no switch), DDB (double declining switching to
straight line — `VDB`), SYD; convention per asset (full period, mid-period, half-year). Depreciation
starts at month S (start / middle of the timeline period it goes into service in, or the middle of
its fiscal year); age = (months to the day after the period end − S) ÷ 12; accumulated
D(age) = D(n) + f·(D(n+1) − D(n)) over whole years n (SL: (C−S)·k/L; SYD: (C−S)(kL − k(k−1)/2)/(L(L+1)/2);
DB/DDB: `VDB(C,S,L,0,k,factor,no_switch)`). Assets in service before the timeline carry on from
their age at its start. Roll-forward: opening NBV + additions − depreciation = closing, checked
against the assets' NBVs. Linked: register the model's existing PP&E as assets.

## Leases (IFRS 16 / ASC 842)

Rate per period (1+r)^(months/12) − 1; liability at commencement = `NPV(rate, payments)` ×
(1+rate)^(start − 1 + advance); interest on the opening (arrears) or opening − payment (advance);
ROU = liability + initial direct costs − incentives. IFRS 16 / ASC 842 finance: straight-line ROU
amortisation; ASC 842 operating: one straight-line cost (payments + IDC − incentives) ÷ term with
the ROU amortisation as the plug (cost − interest). Current portion = closing − closing a year
later. Check: liability and ROU both 0 at the end of the term. The lease must end inside the
timeline.

## Deferred revenue

Daily (days of service in the period ÷ days of service) or monthly (calendar months) recognition;
billings in the period of the billing date; opening = billed before the timeline − recognised
before it; closing checked against Σ (billed to date − recognised to date). Negative = contract
asset.

## Cap table

Columns are founding + rounds (not timeline periods). Pool top-up before the money
X = (t·k·E − P)/(1 − t·k) with k = (pre + investment)/pre (target of the post-money before SAFEs
and notes convert), after the money X = (t·(E + new + converted) − P)/(1 − t); price = pre ÷ (E + X);
SAFE/note conversion price = min(price·(1 − discount), cap ÷ E), notes with simple interest.
Exit: 1x non-participating, pari passu; value per common share = max(0, min over every set S of
converting series of (exit − preferences of the others) ÷ (common + shares of S)) — the
equilibrium; below the total preference the preferences share pro rata. The option pool counts as
common at exit (exercised, no strike). `src/finance/blocks/waterfall.ts` (LP/GP fund tiers) is not
reused: different tiers.

Tests: `tests/finance/schedules.test.ts` (hand-computed values for every schedule, and all four
linked into one model that still balances), `tests/e2e/flows/consolidation-schedules.spec.ts`.
