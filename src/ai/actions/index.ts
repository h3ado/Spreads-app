/**
 * Guided actions: the assistant started for one job with a focused system addition
 * (src/ai/prompts) and a constrained tool set. They run on the normal agent loop, so
 * every write is still a proposal the user approves, applied as one undo step.
 *
 *  - build-model: plan, then build sheets (build_sheet) and check the result with the
 *    finance model check;
 *  - explain: read-only walkthrough from summarize_model;
 *  - explain-number: plain-English walk-through of one cell's precedent chain, sent by
 *    the app as an untrusted payload (src/ai/review/payload.ts);
 *  - fix-error: one fix_formula proposal for a cell showing an error, with the
 *    deterministic context gathered in code first (context.ts);
 *  - variance-commentary: one-line comments for the largest variances of a variance block
 *    (src/finance/variance), proposed as write_range calls into its Commentary cells.
 *
 * "Formula from a description" is not a conversation: see formula.ts.
 */
import type { Change } from '../tools/write'
import type { ToolContext } from '../tools/read'
import type { ToolName } from '../tools/schemas'
import { MODEL_RULE_INFO } from '../../audit/model-check'
import { cellAddress, quoteSheet } from '../a1'
import { runModelCheck } from '../tools/engine'
import { activeWorkbook } from '../tools/workbook'
import { BUILD_MODEL_PROMPT } from '../prompts/build-model'
import { EXPLAIN_NUMBER_PROMPT, EXPLAIN_PROMPT } from '../prompts/explain'
import { FIX_ERROR_PROMPT } from '../prompts/fix-error'
import { VARIANCE_COMMENTARY_PROMPT } from '../prompts/variance'

export type ActionId = 'build-model' | 'explain' | 'explain-number' | 'fix-error' | 'variance-commentary'

export interface AfterApplyReport {
  /** Merged into the tool result Claude reads. */
  result: Record<string, unknown>
  /** One line for the panel. */
  label: string
  ok: boolean
}

export interface ActionSpec {
  id: ActionId
  title: string
  /** Fixed system text added after the base prompt. */
  prompt: string
  tools: readonly ToolName[]
  /** Runs after an approved proposal has been applied (and recalculated). */
  afterApply?: (ctx: ToolContext, applied: Change[]) => Promise<AfterApplyReport | null>
}

const READ_ONLY: ToolName[] = ['describe_selection', 'evaluate_formula', 'find', 'list_names', 'list_sheets', 'list_test_results', 'read_range', 'summarize_model', 'trace_dependents', 'trace_precedents']

/** The model check over the sheets a proposal wrote to, as a short report. */
export async function checkBuiltSheets(ctx: ToolContext, applied: Change[]): Promise<AfterApplyReport | null> {
  const workbook = activeWorkbook(ctx.univerAPI)
  const names = new Set(applied.map((c) => String(c.input.sheet ?? c.input.range ?? '').split('!')[0].replace(/^'|'$/g, '').toLowerCase()).filter(Boolean))
  const sheets = workbook.getSheets().filter((s) => names.has(s.getSheetName().toLowerCase()))
  if (!sheets.length) return null
  const { findings, truncated } = await runModelCheck(ctx, sheets.map((s) => s.getSheetId()))
  const nameOf = new Map(workbook.getSheets().map((s) => [s.getSheetId(), s.getSheetName()]))
  const listed = findings.slice(0, 20).map((f) => ({
    cell: `${quoteSheet(nameOf.get(f.sheetId) ?? f.sheetId)}!${cellAddress(f.row, f.column)}`,
    rule: MODEL_RULE_INFO[f.rule].label,
    severity: f.severity,
    reason: f.reason,
    ...(f.formula ? { formula: f.formula } : {}),
  }))
  const count = findings.length
  return {
    ok: count === 0,
    label: count ? `Model check: ${count}${truncated ? '+' : ''} issue${count === 1 ? '' : 's'} (${[...new Set(listed.map((f) => f.rule.toLowerCase()))].slice(0, 3).join(', ')})` : 'Model check: no issues',
    result: { model_check: { sheets: sheets.map((s) => s.getSheetName()), issues: count, findings: listed, ...(count > listed.length ? { more: count - listed.length } : {}) } },
  }
}

export const ACTIONS: Record<ActionId, ActionSpec> = {
  'build-model': {
    id: 'build-model',
    title: 'Build a model',
    prompt: BUILD_MODEL_PROMPT,
    tools: ['add_sheet', 'apply_cell_style', 'build_sheet', 'create_chart', 'define_name', 'describe_selection', 'format_range', 'freeze_panes', 'list_names', 'list_sheets', 'read_range', 'set_column_widths', 'summarize_model', 'write_range'],
    afterApply: checkBuiltSheets,
  },
  explain: {
    id: 'explain',
    title: 'Explain',
    prompt: EXPLAIN_PROMPT,
    tools: READ_ONLY,
  },
  // "Explain this number" (src/ai/review): the precedent chain travels in the user message; a few read tools for a closer look.
  'explain-number': {
    id: 'explain-number',
    title: 'Explain this number',
    prompt: EXPLAIN_NUMBER_PROMPT,
    tools: ['evaluate_formula', 'explain_cell', 'read_range', 'trace_precedents'],
  },
  // "Draft commentary with AI" (src/finance/variance/commentary.ts): the lines travel in the user message.
  'variance-commentary': {
    id: 'variance-commentary',
    title: 'Draft variance commentary',
    prompt: VARIANCE_COMMENTARY_PROMPT,
    tools: ['read_range', 'write_range'],
  },
  'fix-error': {
    id: 'fix-error',
    title: 'Fix an error',
    prompt: FIX_ERROR_PROMPT,
    tools: ['describe_selection', 'evaluate_formula', 'fix_formula', 'list_names', 'read_range', 'trace_precedents'],
  },
}
