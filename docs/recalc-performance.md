# Recalculation performance

Measured 2026-12-09 on an Apple M3 Pro (Node 24, Chrome in the Claude desktop Browser pane),
Univer `@univerjs/engine-formula` 1.6.3.

## How to measure

- Headless (the real engine, same plugins and extensions as the formula worker):
  `RECALC_BENCH=1 npx vitest run tests/perf/bench.test.ts --silent=false`.
  `RECALC_BENCH_STOCK=1` runs without the speed-ups in `src/functions/perf/`;
  `RECALC_BENCH_ONLY=a,b` picks workbooks; `RECALC_BENCH_SIZE` scales them.
- Profile: `RECALC_PROFILE=a RECALC_PROFILE_PHASE=edit|full|load RECALC_PROFILE_OUT=<dir> npx vitest run tests/perf/profile.test.ts --silent=false`
  prints the top functions by self and inclusive time and writes a `.cpuprofile`.
- Browser (formula worker + UI thread): start a dev server (`npx vite --port 5185 --strictPort`;
  add `VITE_RECALC_PERF=off` to time the stock engine), then in the page's console:
  `const { runBrowserBench } = await import('/tests/perf/browser-bench.ts'); await runBrowserBench('a')`.
  It replaces the open workbook.

Workbooks (`tests/perf/workbooks.ts`, seeded):

| | workbook | formulas |
|---|---|---|
| (a) | `=B{n}*C{n}+SUM(D{n}:F{n})` on 45,455 rows, plus every tenth row `=A{n}+G{n-10}` (a cross-row chain) | 50,001 distinct |
| (b) | `=B1*C1+1` filled down 50,000 rows (one shared formula) | 50,000 |
| (c) | 50,000-row value sheet (200k cells); 5,000 formulas, half `SUMIFS` with two criteria, half `XLOOKUP`, over whole columns of it | 5,000 |
| (d) | `=A{n-1}+1` chain | 9,999 |

(c) is unchanged by the patch (its 5,000 formulas fit the stock cache); its run-to-run spread is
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
- Heavy aggregate functions ((c)): the cost is inside `SUMIFS`/`XLOOKUP`, not in scheduling.
  A replacement `SUMIFS`/`COUNTIFS`/`AVERAGEIFS` that tests criteria on raw cell values (and
  memoises the criterion mask per range and criterion within one calculation) and an exact-match
  index for `XLOOKUP` per range per calculation would likely give 10x+ on (c). They are function
  replacements like those already in `src/functions/` (no fork), but need careful Excel criteria
  semantics (wildcards, operators, numbers stored as text, blanks, errors) and parity cases.
- Full recalculation (~1.6 s at 50,000) is now mostly interpretation (~16 µs per formula, much of
  it creating reference and value objects); improving it is interpreter work inside the engine.
- `SetArrayFormulaDataMutation` sends the whole spill map of the workbook after every calculation
  that touches a spill; a workbook with many large spills would pay for that per edit (not measured
  here; none of the four workbooks spill).
