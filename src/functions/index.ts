import type { BaseFunction, IFunctionInfo, IFunctionNames } from '@univerjs/preset-sheets-core'
import type { Ctor, FUniver } from '@univerjs/presets'

/**
 * Extension point for spreadsheet functions that the Univer core lacks or gets wrong.
 *
 * Formulas calculate in a Web Worker, so everything here is loaded twice:
 * once on the UI thread (src/univer/setup.ts) and once in the worker
 * (src/univer/worker.ts). Keep this module free of DOM and UI imports.
 */

/** Function classes to register with the formula engine, on both threads. */
export const customFunctions: Array<[Ctor<BaseFunction>, IFunctionNames]> = []

/** Help text shown in formula autocomplete and the function picker (UI thread only). */
export const customFunctionDescriptions: IFunctionInfo[] = []

export interface FormulaExtensionContext {
  univerAPI: FUniver
  thread: 'main' | 'worker'
}

/** Runs once per thread after the engine starts, for anything that needs the live API. */
export function installFormulaExtensions(_context: FormulaExtensionContext): void {}
