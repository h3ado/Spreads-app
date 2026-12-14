/**
 * Script languages. The runner, the sandbox worker and the custom-function
 * bridge only talk to a `ScriptLanguage`; JavaScript is the one built in.
 *
 * A second language (Python through Pyodide, planned for src/python/) plugs in
 * by implementing this interface for its own worker: run a script against the
 * same `Workbook` client (src/scripts/client.ts), and load/call custom
 * functions with the same plain values (numbers, strings, booleans, null and
 * rows of them).
 */
import type { Workbook } from './client'
import type { ScriptLanguageId } from './model'
import type { ScriptError, UdfInfo, UdfValue } from './protocol'
import { checkSource, type Compiler, scriptPosition } from './sandbox'
import { parseCustomFunctions } from './udf-parse'

export interface ScriptConsole {
  log(...args: unknown[]): void
  info(...args: unknown[]): void
  warn(...args: unknown[]): void
  error(...args: unknown[]): void
}

export interface LoadedFunctions {
  infos: UdfInfo[]
  errors: ScriptError[]
  call(name: string, args: UdfValue[]): Promise<unknown>
}

export interface ScriptLanguage {
  readonly id: ScriptLanguageId
  /** Runs a script. Resolves to what `main` returned, as text; rejects with a ScriptFailure. */
  run(script: { name: string; source: string }, env: { workbook: Workbook; console: ScriptConsole }): Promise<string | undefined>
  /** Loads the custom functions declared in these scripts (their top-level code runs without a workbook). */
  loadFunctions(scripts: Array<{ name: string; source: string }>, env: { console: ScriptConsole }): Promise<LoadedFunctions>
  /** Describes an error raised while a script ran, with its line in the script when known. */
  describeError(error: unknown, script: string): ScriptError
}

/** A script error with its position in the script. */
export class ScriptFailure extends Error {
  constructor(readonly detail: ScriptError) {
    super(detail.message)
  }
}

export const fileNameOf = (name: string) => `${name.replace(/[^\w.-]/g, '_') || 'script'}.js`

function isErrorLike(value: unknown): value is Error {
  return typeof value === 'object' && value !== null && typeof (value as Error).message === 'string' && typeof (value as Error).name === 'string'
}

/** Text for the output panel: strings as they are, everything else as JSON where possible. */
export function formatValue(value: unknown): string {
  if (typeof value === 'string') return value
  if (isErrorLike(value)) return `${value.name}: ${value.message}`
  if (value === undefined) return 'undefined'
  if (typeof value === 'function') return `[function ${value.name || 'anonymous'}]`
  try {
    const seen = new WeakSet()
    return JSON.stringify(value, (_key, v) => {
      if (typeof v === 'object' && v !== null) {
        if (seen.has(v)) return '[circular]'
        seen.add(v)
      }
      if (typeof v === 'bigint') return `${v}n`
      if (v === undefined) return null
      return v
    }) ?? String(value)
  } catch {
    return String(value)
  }
}

function failure(error: unknown, fileName: string, compiler: Compiler, script: string): ScriptFailure {
  if (error instanceof ScriptFailure) return error
  // Errors may come from another realm (a vm context in tests), so no instanceof checks.
  const err = isErrorLike(error) ? error : new Error(formatValue(error))
  const position = scriptPosition((err as Error & { scriptStack?: string }).scriptStack ?? err.stack, fileName, compiler.lineOffset)
  const message = err.name === 'SyntaxError' ? `Syntax error: ${err.message}` : err.message
  return new ScriptFailure({ message, script, ...(position ?? {}) })
}

/** Values a script may return to a cell; anything else is an error. */
export function toUdfValue(value: unknown): UdfValue {
  const scalar = (v: unknown): string | number | boolean | null => {
    if (v === null || v === undefined) return null
    if (typeof v === 'number') {
      if (!Number.isFinite(v)) throw new Error('The function returned a number that is not finite.')
      return v
    }
    if (typeof v === 'string' || typeof v === 'boolean') return v
    if (Object.prototype.toString.call(v) === '[object Date]') return (v as Date).toISOString()
    if (typeof v === 'bigint') return Number(v)
    throw new Error(`The function returned ${Array.isArray(v) ? 'a nested array' : `a ${typeof v}`}; return a number, text, a boolean or rows of them.`)
  }
  if (Array.isArray(value)) {
    if (!value.length) throw new Error('The function returned an empty array.')
    // A flat array spills down one column.
    const rows = value.every((row) => Array.isArray(row)) ? (value as unknown[][]) : value.map((v) => [v])
    const width = Math.max(...rows.map((row) => row.length))
    if (!width) throw new Error('The function returned an empty array.')
    return rows.map((row) => Array.from({ length: width }, (_, i) => scalar(row[i] ?? null)))
  }
  return scalar(value)
}

const noWorkbook = new Proxy({}, {
  get() {
    throw new Error('Custom functions cannot use the workbook API: they calculate from their arguments only.')
  },
})

export function javascriptLanguage(compiler: Compiler): ScriptLanguage {
  const compile = (name: string, source: string, tail: string, params: string[]) => {
    const fileName = fileNameOf(name)
    const problem = checkSource(source)
    if (problem) throw new ScriptFailure({ message: problem.message, line: problem.line, column: problem.column, script: name })
    try {
      return { fn: compiler.compile(fileName, params, `${source}\n;${tail}`), fileName }
    } catch (error) {
      throw failure(error, fileName, compiler, name)
    }
  }
  return {
    id: 'javascript',
    describeError: (error, script) => failure(error, fileNameOf(script), compiler, script).detail,
    async run(script, env) {
      const { fn, fileName } = compile(script.name, script.source, "return typeof main === 'function' ? main : undefined", ['workbook', 'console'])
      try {
        const main = await fn(env.workbook, env.console)
        const result = typeof main === 'function' ? await (main as (w: unknown) => unknown)(env.workbook) : undefined
        return result === undefined ? undefined : formatValue(result)
      } catch (error) {
        throw failure(error, fileName, compiler, script.name)
      }
    },
    async loadFunctions(scripts, env) {
      const infos: UdfInfo[] = []
      const errors: ScriptError[] = []
      const table = new Map<string, { fn: (...args: unknown[]) => unknown; fileName: string; script: string }>()
      for (const script of scripts) {
        const parsed = parseCustomFunctions(script.source, script.name)
        for (const p of parsed.problems) errors.push({ message: p.message, line: p.line, script: script.name })
        if (!parsed.functions.length) continue
        const names = [...new Set(parsed.functions.map((f) => f.functionName))]
        try {
          const { fn, fileName } = compile(script.name, script.source, `return { ${names.map((n) => `${JSON.stringify(n)}: typeof ${n} === 'function' ? ${n} : undefined`).join(', ')} }`, ['workbook', 'console'])
          let exported: Record<string, unknown>
          try {
            exported = (await fn(noWorkbook, env.console)) as Record<string, unknown>
          } catch (error) {
            throw failure(error, fileName, compiler, script.name)
          }
          for (const info of parsed.functions) {
            const f = exported[info.functionName]
            if (typeof f !== 'function') continue
            if (table.has(info.name)) {
              errors.push({ message: `${info.name} is declared in more than one script; the one in "${table.get(info.name)!.script}" is used.`, script: script.name })
              continue
            }
            table.set(info.name, { fn: f as (...args: unknown[]) => unknown, fileName, script: script.name })
            infos.push(info)
          }
        } catch (error) {
          errors.push(error instanceof ScriptFailure ? error.detail : { message: String(error), script: script.name })
        }
      }
      return {
        infos,
        errors,
        async call(name, args) {
          const entry = table.get(name)
          if (!entry) throw new Error(`${name} is not defined.`)
          try {
            return toUdfValue(await entry.fn(...args))
          } catch (error) {
            const f = failure(error, entry.fileName, compiler, entry.script)
            throw new Error(f.detail.line ? `${f.message} (line ${f.detail.line} of ${entry.script})` : f.message)
          }
        },
      }
    },
  }
}
