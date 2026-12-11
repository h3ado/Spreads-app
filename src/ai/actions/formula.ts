/**
 * "Formula from a description" (the fx box next to the formula bar): one short
 * exchange, not a conversation. The app reads a bounded context around the target
 * cell, Claude answers with ONE propose_formula call (it may read one more bounded
 * range first), and the formula is checked before anyone sees it:
 *
 *  - it must parse and call only functions the engine supports (the list goes in the
 *    system prompt; a proposal with any other function is sent back to be repaired,
 *    at most twice);
 *  - its result is evaluated in the target cell without writing anything, so the box
 *    shows the value before the user presses Insert.
 *
 * Insert writes the formula through the same write path as the assistant's proposals
 * (one undo step, an ordinary command for collaboration).
 */
import type Anthropic from '@anthropic-ai/sdk'
import type { EvalValue } from '../../audit/engine'
import { cellAddress, quoteSheet } from '../a1'
import { formulaSystemPrompt } from '../prompts/formula'
import type { AiRequestBody } from '../request'
import { evaluateIn, injectorOf, scalarOf } from '../tools/engine'
import { checkFormula, describeCheck, supportedFunctionNames } from '../tools/functions'
import { readBlock, type ToolContext } from '../tools/read'
import { TOOLS } from '../tools/schemas'
import { applyChanges, prepareChange, settle } from '../tools/write'
import { activeWorkbook, resolveRange, ToolError } from '../tools/workbook'
import type { AiTransport } from '../transport'
import { addUsage, EMPTY_USAGE, type UsageTotals } from '../usage'
import { gatherFormulaContext } from './context'

/** Turns at most: a read, a proposal, and two repairs. */
const MAX_TURNS = 4
const MAX_REPAIRS = 2
const READ_CAP = 400

export const PROPOSE_FORMULA_TOOL: Anthropic.Beta.BetaTool = Object.freeze({
  name: 'propose_formula',
  description: 'Proposes the one formula for the target cell. The app checks it, evaluates it in the target cell and shows the user the result with Insert and Cancel.',
  input_schema: {
    type: 'object',
    properties: {
      formula: { type: 'string', description: 'The formula, starting with "=".' },
      explanation: { type: 'string', description: 'One sentence: what it calculates and any assumption made.' },
    },
    required: ['formula', 'explanation'],
    additionalProperties: false,
  },
  strict: true,
}) as Anthropic.Beta.BetaTool

const READ_TOOL = TOOLS.find((t) => t.name === 'read_range')!

export interface FormulaPreview {
  /** What the cell would show (the top-left value of an array). */
  value: string
  kind: 'value' | 'error' | 'array'
  /** For arrays: the size of the spill and its first values. */
  rows?: number
  columns?: number
  items?: string[]
}

export type FormulaOutcome =
  | { ok: true; formula: string; explanation: string; preview: FormulaPreview; target: string; usage: UsageTotals; repairs: number }
  | { ok: false; message: string; usage: UsageTotals }

const show = (value: unknown) => (value === null || value === undefined ? '' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value))

export function previewOf(value: EvalValue | undefined): FormulaPreview {
  if (!value) return { value: '#VALUE!', kind: 'error' }
  if (value.type === 'array') {
    const items = value.items.map((item) => show(scalarOf(item)))
    return { value: items[0] ?? '', kind: 'array', rows: value.rows, columns: value.columns, items: items.slice(0, 20) }
  }
  if (value.type === 'lambda') return { value: '#CALC!', kind: 'error' }
  return { value: show(scalarOf(value)), kind: value.type === 'error' ? 'error' : 'value' }
}

export interface FormulaRequestOptions {
  transport: AiTransport
  ctx: ToolContext
  /** The cell the formula is for, e.g. "Sheet1!F2". */
  target: string
  description: string
  signal?: AbortSignal
}

export function formulaRequest(messages: Anthropic.Beta.BetaMessageParam[], functions: readonly string[]): AiRequestBody {
  return {
    max_tokens: 8000,
    thinking: { type: 'adaptive' },
    output_config: { effort: 'low' },
    system: [{ type: 'text', text: formulaSystemPrompt(functions), cache_control: { type: 'ephemeral' } }],
    tools: [READ_TOOL, PROPOSE_FORMULA_TOOL] as Anthropic.Beta.BetaTool[],
    messages,
  }
}

type ToolUse = Anthropic.Beta.BetaToolUseBlock

/** Runs the exchange and returns a checked, evaluated formula (or why there is none). */
export async function generateFormula({ transport, ctx, target, description, signal }: FormulaRequestOptions): Promise<FormulaOutcome> {
  const { sheet, range } = resolveRange(ctx.univerAPI, target)
  const cell = { sheetId: sheet.getSheetId(), row: range.startRow, column: range.startColumn }
  const where = `${quoteSheet(sheet.getSheetName())}!${cellAddress(range.startRow, range.startColumn)}`
  const supported = supportedFunctionNames(injectorOf(ctx))
  const functions = [...supported]
  const names = activeWorkbook(ctx.univerAPI).getDefinedNames().map((n) => n.getName())
  const messages: Anthropic.Beta.BetaMessageParam[] = [{
    role: 'user',
    content: [
      { type: 'text', text: `Formula for ${where}: ${description.trim()}` },
      { type: 'text', text: gatherFormulaContext(ctx, { sheet, row: range.startRow, column: range.startColumn }) },
    ],
  }]
  let usage = EMPTY_USAGE
  let repairs = 0
  let reads = 0
  for (let turn = 0; turn < MAX_TURNS; turn++) {
    if (signal?.aborted) return { ok: false, message: 'Cancelled.', usage }
    const controller = new AbortController()
    signal?.addEventListener('abort', () => controller.abort(), { once: true })
    let message: Anthropic.Beta.BetaMessage
    try {
      const stream = await transport.open(formulaRequest(messages, functions), controller.signal)
      message = await stream.finalMessage()
    } catch (error) {
      return { ok: false, message: signal?.aborted ? 'Cancelled.' : `Claude could not answer: ${error instanceof Error ? error.message : String(error)}`, usage }
    }
    usage = addUsage(usage, message.usage, message.model)
    if (message.stop_reason === 'refusal') return { ok: false, message: 'Claude declined this request.', usage }
    messages.push({ role: 'assistant', content: message.content as Anthropic.Beta.BetaContentBlockParam[] })
    const uses = message.content.filter((b): b is ToolUse => b.type === 'tool_use')
    if (!uses.length) {
      const text = message.content.filter((b) => b.type === 'text').map((b) => (b as { text: string }).text).join(' ').trim()
      return { ok: false, message: text || 'Claude did not propose a formula.', usage }
    }
    const results: Anthropic.Beta.BetaToolResultBlockParam[] = []
    let accepted: FormulaOutcome | null = null
    for (const use of uses) {
      const input = (use.input ?? {}) as Record<string, unknown>
      if (use.name === 'read_range' && reads < 1 && typeof input.range === 'string') {
        reads++
        try {
          results.push({ type: 'tool_result', tool_use_id: use.id, content: JSON.stringify(readBlock(ctx, input.range, { formulas: true, cap: READ_CAP })) })
        } catch (error) {
          results.push({ type: 'tool_result', tool_use_id: use.id, is_error: true, content: error instanceof Error ? error.message : String(error) })
        }
        continue
      }
      if (use.name !== 'propose_formula' || accepted) {
        results.push({ type: 'tool_result', tool_use_id: use.id, is_error: true, content: use.name === 'read_range' ? 'Only one read is allowed; propose the formula now.' : 'Call propose_formula once.' })
        continue
      }
      const formula = typeof input.formula === 'string' ? input.formula.trim() : ''
      const check = formula.startsWith('=') ? checkFormula(formula, supported, names) : { ok: false, unknown: [], syntax: 'The formula must start with "=".' }
      if (!check.ok) {
        repairs++
        results.push({ type: 'tool_result', tool_use_id: use.id, is_error: true, content: JSON.stringify({ status: 'refused', problem: describeCheck(check), note: 'Propose a corrected formula with propose_formula, using only supported functions.' }) })
        continue
      }
      const [value] = await evaluateIn(ctx, cell, [formula.slice(1)])
      accepted = { ok: true, formula, explanation: typeof input.explanation === 'string' ? input.explanation.trim() : '', preview: previewOf(value), target: where, usage, repairs }
    }
    if (accepted) return { ...accepted, usage }
    if (repairs > MAX_REPAIRS) return { ok: false, message: 'Claude kept proposing functions this app does not support.', usage }
    messages.push({ role: 'user', content: results })
  }
  return { ok: false, message: 'Claude did not settle on a formula.', usage }
}

/** Writes the accepted formula into its cell as one undo step. */
export async function insertFormula(ctx: ToolContext, target: string, formula: string): Promise<void> {
  const change = prepareChange(ctx, `formula-${Date.now()}`, 'write_range', { range: target, values: [[formula]] })
  const [outcome] = await applyChanges(ctx, [change])
  if (!outcome?.ok) throw new ToolError(outcome?.message ?? 'The formula could not be written.')
  await settle(ctx.univerAPI)
}
