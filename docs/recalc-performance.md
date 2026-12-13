# Recalculation performance

Start-up time (bundle split, lazy chunks, size budget) is in [performance.md](performance.md).

Measured 2026-12-09 on an Apple M3 Pro (Node 24, Chrome in the Claude desktop Browser pane),
Univer `@univerjs/engine-formula` 1.6.3.

## How to measure

- Headless (the real engine, same plugins and extensions as the formula worker):
  `RECALC_BENCH=1 npx vitest run tests/perf/bench.test.ts --silent=false`.
  `RECALC_BENCH_STOCK=1` runs without the speed-ups in `src/functions/perf/`, `RECALC_BENCH_FAST=off`
  without the fast lookups in `src/functions/fast/`;
  `RECALC_BENCH_ONLY=a,b` picks workbooks; `RECALC_BENCH_SIZE` scales them.
- Profile: `RECALC_PROFILE=a RECALC_PROFILE_PHASE=edit|full|load RECALC_PROFILE_OUT=<dir> npx vitest run tests/perf/profile.test.ts --silent=false`
  prints the top functions by self and inclusive time and writes a `.cpuprofile`.
- Browser (formula worker + UI thread): start a dev server (`npx vite --port 5185 --strictPort`;
  add `VITE_RECALC_PERF=off` / `VITE_FAST_LOOKUPS=off` to time the stock engine), then in the page's console:
  `const { runBrowserBench } = await import('/tests/perf/browser-bench.ts'); await runBrowserBench('a')`.
  It replaces the open workbook.

Workbooks (`tests/perf/workbooks.ts`, seeded):

| | workbook | formulas |
|---|---|---|
| (a) | `=B{n}*C{n}+SUM(D{n}:F{n})` on 45,455 rows, plus every tenth row `=A{n}+G{n-10}` (a cross-row chain) | 50,001 distinct |
| (b) | `=B1*C1+1` filled down 50,000 rows (one shared formula) | 50,000 |
| (c) | 50,000-row value sheet (200k cells); 5,000 formulas, half `SUMIFS` with two criteria, half `XLOOKUP`, over whole columns of it | 5,000 |
| (d) | `=A{n-1}+1` chain | 9,999 |

(c) is unchanged by the parse-cache patch (its 5,000 formulas fit the stock cache; see "Fast lookups" for what did change it); its run-to-run spread is
large (38-62 s for the many-formula edit, stock and patched alike) because another agent was
using the machine during the later runs. Heap is `heapUsed` after a forced GC with the workbook loaded.

Edits: "→ 1" changes an input feeding one formula; "→ ~1,000" changes one feeding about a
thousand ((a): a G-chain input 10,000 rows from the end; (c): a data cell every formula reads,
so all 5,000; (d): 1,000 links from the end). "Full" is a forced recalculation of everything.
Times are medians in ms; headless times include applying the results to the workbook model.

## Results

### Headless

| workbook | load + calc | edit → 1 | edit → ~1,000 | full recalc | heap after load |
|---|---|---|---|---|---|
| (a) stock | 4,279 | 1,832 | 1,817 | 4,156 | 228 MB |
| (a) patched | 3,016 | **258** | **270** | **1,611** | 369 MB |
| (b) stock | 1,594 | 552 | – | 1,625 | 204 MB |
| (b) patched | 1,315 | **262** | – | **932** | 279 MB |
| (c) stock | 42,188 | 294 | 38,250 | 41,942 | 169 MB |
| (c) patched | 47,266 | 297 | 48,950 | 66,523 | 169 MB |
| (c) fast lookups (2026-12-10) | **831** | 228 | **471** | **477** | 174 MB |
| (d) stock | 379 | 153 | 159 | 354 | |
| (d) patched | 333 | **56** | **63** | **186** | 143 MB |

### Browser (dev build, formula worker)

"Applied" = from `setValue` on the UI thread to the results applied on the UI thread;
"settled" = until the UI thread's next free task (every listener has run). Painting is one
animation frame on top: the Long Animation Frames API shows the worker-message handler at
~11 ms and the grid's frame callback at ~9 ms after an edit in (a). (Frame timings proper could
not be taken: the pane draws one frame a second when the window is not in front.)

Stock and patched measured back to back in the same tab (`VITE_RECALC_PERF=off` on port 5186):

| workbook | load + calc | edit → 1 applied / settled | edit → ~1,000 applied / settled | full recalc applied / settled |
|---|---|---|---|---|
| (a) stock | 3,845 | 1,403 / 1,408 | 1,488 / 1,493 | 3,349 / 3,357 |
| (a) patched | 3,066 | **193 / 198** | **201 / 206** | **1,414 / 1,421** |
| (b) stock | 1,720 | 483 / 490 | – | 1,397 / 1,403 |
| (b) patched | 1,422 | **219 / 223** | – | **840 / 847** |
| (d) stock | 435 | 129 / 129 | 140 / 144 | 299 / 304 |
| (d) patched | 410 | **51 / 51** | **59 / 63** | **172 / 176** |

An earlier stock run of (a), with the machine less busy, gave 1,715 ms per edit and 3,799 ms
full. (c) was not run in the browser (minutes per run; its cost is all in the worker, as headless).
The probe cell read after each run matched between stock and patched.

## Where the time went (stock, (a), one edit feeding one formula, 1.7-1.8 s)

From the CPU profile (`tests/perf/profile.test.ts`):

- **~1.2-1.4 s: re-parsing every formula.** Each recalculation, `FormulaDependencyGenerator.generate`
  walks *all* formulas (`_generateTreeList`), asks for each one's syntax tree
  (`generateAstNode` → lexer → `AstTreeBuilder.parse`), and evaluates its reference nodes to
  get the ranges it reads (`_getRangeListByNode`). Trees are cached in
  `FormulaCacheService._asts`, an LRU of **5,000** entries keyed by text *and cell position*;
  a workbook with more formula cells than that overflows it, and because every pass visits
  formulas in the same order the LRU evicts each tree just before it is needed again: 0% hits.
  The resolved ranges are cached per tree object (`_reusableRanges`, a WeakMap), so they were
  lost with the tree. Parsing also dominated the evaluation pass of a full recalculation.
- **Dirty detection is fine.** A single edit does not trigger a near-full recalculation:
  the engine searches its R-tree dependency index for the dirty range and evaluates only the
  formulas downstream (1 for "→ 1"). What costs is the O(all formulas) preparation pass that
  runs before it on every edit.
- **Interpretation** of the formulas that do run is small for (a)/(b)/(d) edits, and is all of
  the cost for (c): each `SUMIFS` over 50,000 rows takes ~14 ms (`getPairedRangeAndCriteriaResult`
  builds a boolean value object per row per criterion, then intersects and filters them;
  ~25% of the time is garbage collection), each `XLOOKUP` ~2 ms.
- **Worker → UI transfer and apply** are small: in the browser, results applied on the UI thread
  ~250 ms after an edit in patched (a), close to the headless figure; the
  `SetFormulaCalculationResultMutation` carries only the cells that were calculated.

After the fix, the remaining ~260 ms of an edit in (a) is spread over the same per-edit pass,
none of it parsing: collecting the formula data from every sheet's cell matrix
(`FormulaDataModel._collectFormulaData`, ~55 ms), creating a dependency-tree object per formula
(`_registerFormulas`, ~55 ms), per-formula dirty checks (`_includeTree`, which walks each tree
looking for volatile functions, ~25 ms), rebuilding the R-tree (~30 ms), and setup. It grows
linearly: about 0.5 ms per 100 formulas, so ~1 s at ~200,000 formulas.

## What changed

`src/functions/perf/` (installed on the calculating thread only, from `installFormulaExtensions`;
fail-safe: if an internal is missing it logs once and leaves stock behaviour):

- **`parse-cache.ts`**: raises the syntax-tree cache limit from 5,000 to 100,000, so every
  formula's tree (and with it its resolved ranges) survives between recalculations. Cost:
  ~2.8 KB of heap per formula cell (+141 MB at 50,000 distinct formulas, +75 MB for one formula
  filled 50,000 rows). Raising the lexer-tree cache too was measured and dropped (+100 MB, no gain).
- The same file **drops the tree cache when a defined name, table or sheet is added, removed or
  renamed**. Keeping trees exposed a stale-tree bug that stock Univer 1.6.3 has in small
  workbooks too (and that the overflowing cache hid in big ones): a formula entered before its
  defined name exists keeps `#NAME?` after the name is defined. Now fixed.

Engine internals touched (re-check before upgrading Univer): `AstTreeBuilder.cacheService`
(`FormulaCacheService`, not exported), its `_asts` `LRUMap` (`limit`, `clear()`), and the mutation
ids in `STALE_TREES`. `VITE_RECALC_PERF=off` turns the speed-ups off in a dev build;
`createHeadlessEngine({ perf: false })` in tests.

## Correctness checks

- `tests/perf/equivalence.test.ts` (always on, ~5 s): a patched and a stock engine get the
  same workbook and the same random edit sequences (three seeds, 16 steps each) and are compared
  cell by cell, spills included, after every step; then the patched engine is compared against a
  forced full recalculation of itself. The workbook has spills and the spill operator, LET/LAMBDA
  (rewritten forms included), RAND/NOW/OFFSET/INDIRECT/INDEX (RAND is checked to change on every
  recalculation), an iterative circular pair, defined names, a second sheet, a filled formula,
  and inserted/deleted rows. The stock engine's tree cache is shrunk so it evicts as it does in
  a big workbook. Turning off the cache drop on name changes makes all four tests fail.
- `tests/perf/install.test.ts`: installed limit, `perf: false`, and the fail-safe path.
- Full suite, parity included (903 Excel cases, no known differences).

## Fast lookups (SUMIFS, XLOOKUP and siblings), 2026-12-10

`src/functions/fast/` replaces SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS, SUMIF, COUNTIF,
AVERAGEIF, XLOOKUP, XMATCH, MATCH (so INDEX/MATCH), VLOOKUP and HLOOKUP with subclasses of
Univer's own classes that change only how matching cells are found. Registered on both threads
from `src/functions/index.ts`; `VITE_FAST_LOOKUPS=off` (dev server), `createHeadlessEngine({ fast: false })`
(tests) and `RECALC_BENCH_FAST=off` (benchmark, profile) register the stock functions instead.

### Where the time went (stock, (c), full recalculation, 49 s)

From the CPU profile: 32 s inside the 2,500 SUMIFS (`getPairedRangeAndCriteriaResult`: for each
formula and criterion, a comparison value object per row, `filterSameValueObjectResult` per row,
`booleanObjectIntersection`, `pick`), 4.4 s inside the 2,500 XLOOKUP linear scans (`_isExactMatch`
per row), 10.5 s garbage collection of those per-row objects. Reading the ranges was not the cost:
the engine already builds each range array once per calculation (`toArrayValueObject`, 0.3 s).
So the time was in the functions, not the dependency machinery.

### Results

Headless, (c), ms (medians; stock 200k runs timed once, `RECALC_BENCH_RUNS=1`):

| (c) | formulas | load + calc | edit → 1 | edit → all formulas | full recalc | heap |
|---|---|---|---|---|---|---|
| 50k rows, stock | 5,000 | 48,149 | 287 | 48,343 | 50,770 | 169 MB |
| 50k rows, fast | 5,000 | **831** | **228** | **471** | **477** | 174 MB |
| 200k rows, stock | 5,000 | 196,195 | 1,115 | 198,133 | 189,807 | 240 MB |
| 200k rows, fast | 5,000 | **2,005** | **831** | **1,517** | **1,863** | 244 MB |
| 200k rows, fast | 20,000 (`RECALC_BENCH_SIZE=200000`) | 3,262 | 874 | 2,209 | 2,271 | 338 MB |

About 100x on the many-formula edit and the full recalculation at both sizes. The stock run at
`RECALC_BENCH_SIZE=200000` (20,000 formulas) was not timed: it would be about 4 x 196 s per step.
What remains at 50k (~470 ms) is the engine building the four 50,000-row range arrays once per
calculation (~250 ms, half of it parsing untyped text cells as possible numbers in
`stringIsNumberPattern`), the per-edit preparation floor described above, and ~1 µs of work per
formula. "Edit → 1" at 200k is mostly the first use of each 200,000-row range in a calculation.

Browser (dev build, formula worker; applied / settled, ms), (c) at 50k:

| | load + calc | edit → 1 | edit → all formulas | full recalc |
|---|---|---|---|---|
| stock (`VITE_FAST_LOOKUPS=off`) | 28,577 | 210 / 214 | 28,869 / 28,875 | 31,281 / 31,287 |
| fast | 918 | 185 / 187 | 418 / 422 | 401 / 406 |

The probe cell (D3) matched between the two; about 70x in the browser (the stock worker run is
faster than headless stock, which includes more GC pressure from the test process).

### How it works

- **Freshness.** Every cache is a `WeakMap` keyed by the range *array object* the engine hands
  out (`pass-cache.ts`). The engine caches one array per range per calculation and drops it when
  the calculation ends, between iterations of a circular group and before the second pass over
  spilled array formulas; arrays are never changed in place. So cached data is exactly as fresh as
  the array the stock function would read; no invalidation logic of our own. An array is indexed
  on its first use when it is a reference read through the engine cache (*IFS ranges), otherwise
  on its second use in a calculation (`fastTuning.minSightings`), and only from 256 cells.
- **\*IFS** (`range-values.ts`, `criteria.ts`, `aggregate.ts`, `ifs.ts`): each range is grouped by
  distinct value (id per row, rows per value). Each criterion is decided once per *distinct value*
  by Univer's own criteria test: SUMIF's `_handleSingleObject` runs the engine's
  `valueObjectCompare` + `filterSameValueObjectResult` on an array we give it and hands the
  true/false mask to a stand-in sum range that records it (`stock-match.ts`). So operators,
  wildcards and `~`, numbers stored as text, blanks, dates, logical values and errors follow the
  stock rules by construction. Plain equality criteria go through an equality index with the keys
  of Univer's own (`getEqualityValueKeys`: case-folded text, rounded numbers, text read as a
  number), each candidate confirmed by the stock test. Verdicts are cached per range and
  criterion (64 MB budget per range). Several criteria are intersected starting from the one
  with the fewest matching rows. SUM/COUNT/AVERAGE run on a numeric copy of the target range
  with the stock rules (row-major order, first error among matched rows wins, overflow `#NUM!`);
  MAX/MIN call the stock `max()`/`min()` on the matched cells.
- **Lookups** (`lookup-index.ts`, `lookups.ts`): a value → positions index per lookup array
  (rounded numbers, case-folded text, logical values); each candidate is confirmed, in order, by
  the function's own stock comparison (`_isExactMatch` for XLOOKUP, the `orderSearch` rule for
  MATCH, cell `=` for XMATCH/VLOOKUP/HLOOKUP). Each class overrides only the stock search method
  (`_findPosition`, `_getResult`, `_handleSingleObject`, `equalSearch`), so argument handling,
  array lookup values and errors stay Univer's.

Left to the stock code (unchanged results, stock speed): criteria given as arrays or multi-cell
ranges (array results), ranges of different shapes (`#VALUE!`, SUMIF's stretched sum range),
non-reference ranges, computed (non-reference) arrays used once; approximate, binary and wildcard
lookups; date lookup values; and for XMATCH/VLOOKUP/HLOOKUP, lookup values that compare equal to
a blank cell there (blank, 0, "", FALSE).

**A stock inconsistency, and which side the fast code takes.** Univer 1.6.3 answers `range = value`
from a per-calculation inverted index once some earlier formula of the same calculation has
scanned that column, and cell by cell before that. The two disagree in corners: a blank criterion
cell against cells holding "" (the index counts them, cell by cell does not), numbers equal only
after Univer's 12-digit rounding (cell by cell equal, index not), numbers stored as text in XMATCH
(index equal to the number, cell by cell not). Stock results there depend on formula order. The
fast functions always follow the cell-by-cell rules. Neither side is Excel in the blank-criterion
case (Excel reads a blank criterion cell as 0).

Engine internals used (re-check before upgrading Univer): `Sumif.prototype._handleSingleObject`
and its `pick(mask)` call (self-checked at first use; if it misbehaves the fast *IFS stay off);
`Xlookup._findPosition`/`_isExactMatch`, `Xmatch._getResult`, `Match._handleSingleObject`,
`BaseFunction.equalSearch`; `ArrayValueObject.usesInvertedIndexCache`; and the per-calculation
array cache described above.

### Correctness checks

- `tests/functions/fast/ifs.test.ts`, `lookups.test.ts`: random workbooks of awkward values
  (numbers, numbers as text, mixed case, wildcard characters, "", blanks, logical values, errors,
  dates) and 160-200 random formulas per seed over all thirteen functions (every match/search
  mode, 2-D, whole-column, offset and mismatched ranges, criteria from cells), fast engine vs stock
  engine cell by cell, then six rounds of random edits. Thresholds lowered so everything that can
  take the fast path does (asserted). Both engines run with the inverted-index shortcut off so
  the stock side is deterministic (see above).
- `tests/functions/fast/semantics.test.ts`: named Excel cases (numeric text, case, wildcards,
  `~`, "", "=", "<>", errors on matched rows only, first/last match…), each checked to take the
  fast path and to equal stock; the unusual forms checked to fall through.
- `tests/perf/lookup-equivalence.test.ts` (the stale-cache guard): a 3,000-row data sheet and 240
  random formulas, fast vs unmodified stock engine, fourteen random steps per seed (data edits
  changing types, criteria and lookup-value edits, rows inserted/deleted, a column cleared, many
  rows set to one key, the sheet renamed), compared after every step, then against a full
  recalculation. Made deliberately stale (cache keyed by shape instead of array identity) it fails
  on the first data edit.
- Full suite (2,417 tests), parity suite with no known differences.

## What's left, and would a fork be needed

- The per-edit floor (~260 ms at 50,000 formulas, linear) is the engine re-preparing every
  formula before each calculation. Removing it means an incremental dependency generator: keep
  the dependency-tree objects and R-tree between runs and update them from mutations instead of
  rebuilding them, and keep the collected formula data instead of rescanning every sheet. That
  is a rewrite of most of `FormulaDependencyGenerator` (~1,000 lines) and its interplay with
  `FormulaCurrentConfigService`, `DependencyManagerService`, array formulas, address functions,
  features and "other formulas" (conditional formatting, data validation). Wrapping methods is
  not enough for that; it would be in practice a fork of `engine-formula`, with a high risk of
  stale-dependency bugs. Not needed for the 1-second target at 50,000 formulas; worth it only if
  workbooks of several hundred thousand formulas matter.
- Heavy aggregate functions ((c)): done, see "Fast lookups" below (about 90x on (c)).
- Full recalculation (~1.6 s at 50,000) is now mostly interpretation (~16 µs per formula, much of
  it creating reference and value objects); improving it is interpreter work inside the engine.
- `SetArrayFormulaDataMutation` sends the whole spill map of the workbook after every calculation
  that touches a spill; a workbook with many large spills would pay for that per edit (not measured
  here; none of the four workbooks spill).

## Monte Carlo throughput (src/risk), 2026-12-11

Every Monte Carlo trial is one scratch evaluation (src/whatif/scratch.ts): trial inputs laid
over the loaded cells, only formulas downstream of the inputs recalculated, nothing written
back. The first trial records the calculation plan and the rest replay it, so the engine's
dependency pass (about 0.6 s per 50,000 formulas) is paid once per run, not per trial.

On top of that, a run asks the audit reference graph (src/audit) for every formula the outputs
depend on and passes that set as `keep`: replayed plans then skip formulas that are downstream
of an input but feed no output (the loan's balance and principal columns, check cells). If the
graph cannot be sure (a dynamic reference it could not resolve, a walk cut short), nothing is
pruned. `tests/risk/throughput.test.ts` checks that pruned and unpruned runs give identical
results; `RISK_BENCH=1 npx vitest run tests/risk/throughput.test.ts` prints the numbers
(`RISK_PRUNE=0` to turn pruning off, `RISK_TRIALS=n` to change the count).

Headless (Node, this Mac), 10,000 trials:

| Model | Formulas per trial: downstream of inputs → also feeding outputs | Unpruned | Pruned |
|---|---|---|---|
| DCF template (95 formulas), 4 inputs (one correlated pair), share price and EV out | 88 → about 75 | 1,155 trials/s (8.7 s) | 1,396 trials/s (7.2 s) |
| Loan template (2,527 formulas), rate and amount in, total interest and payment out | 1,806 → about 365 | 49 trials/s (204 s) | 178 trials/s (56 s) |

What is left is the interpreter itself: a trial that recalculates almost nothing costs about
0.5 ms (loading the run, resetting the runtime), and the loan's IPMT rows cost about 15 µs each.
Going faster would need evaluating several trials per pass (vectorised values through the
engine), which Univer's engine cannot do without a fork.

Browser (dev build, formula worker, trials sent in ~60 ms chunks over the RPC channel; the
pane was in a background tab for the loan run), 10,000 trials, pruned: DCF 1,600–1,700
trials/s (about 6 s, with or without a RISK.* cell), loan 208 trials/s (48 s).
