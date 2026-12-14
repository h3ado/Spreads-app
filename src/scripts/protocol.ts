/**
 * Messages between the main thread and the script sandbox worker.
 *
 * The sync model (documented for script authors in api-types.ts):
 * every workbook call is a message, and messages are handled strictly in
 * order on the main thread. Calls that return a handle (getActiveWorksheet,
 * getRange, getSelectedRange, addWorksheet…) return it at once and send a
 * "bind" message that fixes what it refers to at that moment; calls that read
 * or write return a Promise. Un-awaited writes still happen in order, and the
 * run waits for all of them before it reports success. The first failing call
 * fails the run, and calls queued after it are skipped, so an error stops a
 * script at the line that caused it, as an exception would.
 */

export type CellValue = string | number | boolean | null

/** What a bind message fixes a handle to. */
export type BindSpec =
  | { kind: 'activeSheet' }
  | { kind: 'sheet'; name: string }
  | { kind: 'sheetId'; id: string }
  | { kind: 'addSheet'; name?: string }
  | { kind: 'selection' }
  | { kind: 'range'; sheet: string; address: string }
  | { kind: 'cell'; parent: string; row: number; column: number }
  | { kind: 'usedRange'; sheet: string; valuesOnly?: boolean }
  | { kind: 'offset'; parent: string; rows: number; columns: number }
  | { kind: 'resize'; parent: string; rows: number; columns: number }
  | { kind: 'entireRow' | 'entireColumn'; parent: string }

export interface FormatSpec {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strikethrough?: boolean
  fontColor?: string
  fill?: string | null
  fontSize?: number
  fontName?: string
  numberFormat?: string
  horizontalAlignment?: 'general' | 'left' | 'center' | 'right'
  verticalAlignment?: 'top' | 'middle' | 'bottom'
  wrapText?: boolean
}

export interface SortKey {
  /** Column index inside the range, from 0. */
  key: number
  ascending?: boolean
}

/** An operation the host carries out. `target` is a handle token. */
export interface CallMessage {
  type: 'call'
  id: number
  op: string
  target?: string
  args: unknown[]
  /** Stack captured where the script made the call, for the error's line number. */
  stack?: string
}

export interface BindMessage {
  type: 'bind'
  token: string
  spec: BindSpec
  stack?: string
}

export type WorkerToMain =
  | CallMessage
  | BindMessage
  | { type: 'console'; level: 'log' | 'info' | 'warn' | 'error'; text: string }
  | { type: 'done'; runId: number; ok: true; result?: string }
  | { type: 'done'; runId: number; ok: false; error: ScriptError }
  | { type: 'ready' }
  | { type: 'udf-defined'; requestId: number; functions: UdfInfo[]; errors: ScriptError[] }
  | { type: 'udf-result'; callId: number; ok: true; value: UdfValue }
  | { type: 'udf-result'; callId: number; ok: false; error: string }
  // Plugins (src/plugins): one sandbox worker per plugin.
  /** `failed`: the plugin's source threw while loading; nothing of it is registered. */
  | { type: 'plugin-loaded'; requestId: number; functions: UdfInfo[]; errors: ScriptError[]; failed?: ScriptError }
  | { type: 'plugin-done'; invokeId: number; ok: true }
  | { type: 'plugin-done'; invokeId: number; ok: false; error: ScriptError }
  | { type: 'plugin-panel'; panelId: string; ui: unknown }

/** What a plugin's sandbox needs to load it (checked by the main thread first, src/plugins/manifest.ts). */
export interface PluginLoadSpec {
  id: string
  name: string
  version: string
  permissions: string[]
  source: string
  /** Declared functions: spreadsheet name (PREFIX.NAME), bare name, description, parameters. */
  functions: UdfInfo[]
  commands: string[]
  panels: string[]
}

export type PluginInvokeKind = 'command' | 'panel-open' | 'panel-event'

export type MainToWorker =
  | { type: 'run'; runId: number; name: string; source: string; allowNetwork: boolean }
  | { type: 'result'; id: number; ok: true; value: unknown }
  | { type: 'result'; id: number; ok: false; error: string }
  | { type: 'udf-define'; requestId: number; scripts: Array<{ name: string; source: string }>; allowNetwork: boolean }
  | { type: 'udf-call'; callId: number; name: string; args: UdfValue[] }
  | { type: 'plugin-load'; requestId: number; plugin: PluginLoadSpec; allowNetwork: boolean }
  | { type: 'plugin-invoke'; invokeId: number; kind: PluginInvokeKind; target: string; event?: unknown }

export interface ScriptError {
  message: string
  /** 1-based line in the script, when known. */
  line?: number
  column?: number
  /** Which script, for errors while loading several (UDFs). */
  script?: string
}

/** A UDF argument or result: a scalar, or rows of scalars (a range or an array). */
export type UdfValue = CellValue | CellValue[][]

export interface UdfParam {
  name: string
  description: string
  optional: boolean
  /** Declared JSDoc type, e.g. "number", "number[][]", "string". */
  type: string
}

export interface UdfInfo {
  /** Spreadsheet name, upper case (e.g. ADDTAX). */
  name: string
  /** The JavaScript function's name. */
  functionName: string
  script: string
  description: string
  params: UdfParam[]
  returns: string
}
