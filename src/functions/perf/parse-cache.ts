import type { Injector } from '@univerjs/presets'
import { AstTreeBuilder } from '@univerjs/engine-formula'
import { ICommandService } from '@univerjs/presets'
import { warnOnce } from './log'

/**
 * Keeps every formula's syntax tree between recalculations.
 *
 * Univer parses a formula into a syntax tree (lexer, then parser) and keeps the
 * tree in `FormulaCacheService`, an LRU map limited to 5,000 trees. The cache
 * key includes the cell position, so a workbook with more than 5,000 formula
 * cells, even one formula filled down, overflows it, and because every
 * recalculation walks all formulas in the same order, the LRU evicts each tree
 * just before it is needed again (a cyclic scan over an LRU hits 0%). So every
 * recalculation re-lexes and re-parses every formula, twice: once to work out
 * dependencies, once to evaluate. The ranges each formula refers to are cached
 * per tree object (`FormulaDependencyGenerator._reusableRanges`, a WeakMap), so
 * a re-parse also loses those and every reference is resolved again.
 * Measured at 50,000 distinct formulas: about 1.4 s of a 1.7 s single-cell edit.
 *
 * The fix raises the tree limit so that workbooks up to AST_CACHE_LIMIT formula
 * cells fit. Cost: about 2.8 KB of heap per distinct formula cell (+140 MB at
 * 50,000 distinct formulas, +75 MB for 50,000 cells of one filled formula),
 * paid only by workbooks that have that many formulas. Above the limit the
 * engine behaves as stock. The lexer-tree cache (2,000) is left alone: with the
 * syntax trees kept it is only consulted on a miss, and raising it cost ~100 MB
 * at 50,000 formulas for no measurable gain.
 *
 * Keeping trees for longer exposed a stale-tree bug that the overflowing cache
 * used to hide in big workbooks (and that small workbooks have in stock Univer
 * 1.6.3): a tree parsed while a name was undefined keeps `#NAME?` after the name
 * is defined, and a name that is deleted and defined again leaves `#REF!`. The
 * engine's own invalidation (`isDirtyDefinedForNode`) only looks at names the
 * tree already knew. So the whole tree cache is dropped whenever a defined name,
 * a table, or a sheet comes, goes or is renamed (rare edits; the next
 * recalculation re-parses once, as stock did every time).
 *
 * Engine internals used (re-check before upgrading Univer):
 *  - `AstTreeBuilder.cacheService` (FormulaCacheService, not exported);
 *  - its `_asts` LRUMap (from @univerjs/core): the public `limit` and `clear()`;
 *  - the mutation ids matched by STALE_TREES.
 */

export const AST_CACHE_LIMIT = 100_000

/** Mutations after which a cached tree may mean something else although its formula text is unchanged. */
export const STALE_TREES = /^formula\.mutation\.(set|remove)-(defined-name|super-table)|^sheet\.mutation\.(insert-sheet|remove-sheet|set-worksheet-name|copy-worksheet)|^sheet\.mutation\.(add|delete|set)-table/

interface LruLike {
  limit: number
  size: number
  clear(): void
}

export function installParseCache(injector: Injector): boolean {
  const builder = injector.get(AstTreeBuilder) as unknown as { cacheService?: { _asts?: LruLike } }
  const asts = builder.cacheService?._asts
  if (!asts || typeof asts.limit !== 'number' || typeof asts.size !== 'number' || typeof asts.clear !== 'function') {
    warnOnce('parse cache', 'FormulaCacheService._asts (an LRUMap with a numeric limit) not found')
    return true
  }
  injector.get(ICommandService).onCommandExecuted((command) => {
    if (STALE_TREES.test(command.id)) asts.clear()
  })
  asts.limit = Math.max(asts.limit, AST_CACHE_LIMIT)
  return true
}
