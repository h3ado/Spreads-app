import type { FUniver, Injector } from '@univerjs/presets'
import { IFormulaRuntimeService, IFunctionService, Lexer } from '@univerjs/engine-formula'
import type { AnchorArray, SpillRanges } from './anchor-array'
import { rewriteForEngine } from './rewrite'
import { registryGeneration } from '../bigsheet/registry'
import { tableLayoutGeneration } from '../tables/layout'
import { installTableEngine, positionOf } from '../tables/engine'
import { mayHaveTableReferences, positionKey } from '../tables/rewrite'

/**
 * Puts the rewrites of rewrite.ts between formula text and Univer's parser.
 *
 * Everything the engine does with a formula starts at one method, the lexer's
 * `treeBuilder(text)`: calculating a cell, working out what it depends on,
 * evaluating a formula on request. Wrapping that method on the engine's lexer
 * instance (as engine-guard.ts wraps the interpreter) means the engine parses
 * the rewritten text while every other part of the app keeps working with the
 * text in the cell. Univer's caches of parsed formulas are keyed by the text
 * they are asked for, so the original text stays the key.
 *
 * Text that needs no rewriting is the overwhelming majority and costs two
 * regular-expression tests; the result for text that does is remembered.
 */

const WRAPPED = Symbol.for('spreadsheet-app.formula-rewrite')
const CACHE_LIMIT = 5000

type Wrappable = object & { [WRAPPED]?: true }

function wrapLexer(injector: Injector): void {
  const lexer = injector.get(Lexer) as Lexer & Wrappable
  if (lexer[WRAPPED]) return
  Object.defineProperty(lexer, WRAPPED, { value: true })
  const cache = new Map<string, string>()
  let generation = `${registryGeneration()}:${tableLayoutGeneration()}`
  const treeBuilder = lexer.treeBuilder.bind(lexer)
  lexer.treeBuilder = (formula, ...rest) => {
    // Which sheets are data sheets, or where the tables are, changed: the same text may now rewrite differently.
    const now = `${registryGeneration()}:${tableLayoutGeneration()}`
    if (generation !== now) {
      generation = now
      cache.clear()
    }
    // Structured references depend on the workbook and, for [@Col], on the cell (src/tables/engine.ts).
    const at = typeof formula === 'string' && mayHaveTableReferences(formula) ? positionOf(injector, rest) : undefined
    const cacheKey = at ? `${positionKey(at)}\0${formula}` : formula
    let text = cache.get(cacheKey)
    if (text === undefined) {
      try {
        text = rewriteForEngine(formula, at)
      } catch {
        // A bug in the rewrite must never cost a formula its calculation.
        text = formula
      }
      if (cache.size >= CACHE_LIMIT) cache.clear()
      cache.set(cacheKey, text)
    }
    return treeBuilder(text, ...rest)
  }
}

/** ANCHORARRAY needs the spill ranges of the calculation in progress, which only the runtime service has. */
function attachAnchorArray(injector: Injector): void {
  const executor = injector.get(IFunctionService).getExecutor('ANCHORARRAY' as never) as unknown as AnchorArray | undefined
  if (executor && typeof executor.attach === 'function') executor.attach(injector.get(IFormulaRuntimeService) as unknown as SpillRanges)
}

/** Installs the rewrites on the engine behind `univerAPI`. Safe to call more than once. */
export function installFormulaRewrites(univerAPI: FUniver): void {
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  // Structured references: caches follow the table layout; the worker takes it from the UI thread (src/tables).
  installTableEngine(injector)
  const install = () => {
    for (const step of [wrapLexer, attachAnchorArray]) {
      try {
        step(injector)
      } catch {
        // The formula services are not registered yet on this thread; the lifecycle hook below retries.
      }
    }
  }
  install()
  univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, install)
}
