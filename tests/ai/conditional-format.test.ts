import { IUniverInstanceService, type Injector } from '@univerjs/presets'
import { UniverSheetsConditionalFormattingPlugin } from '@univerjs/sheets-conditional-formatting'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import type { ToolContext } from '../../src/ai/tools/read'
import { applyChanges, prepareChange } from '../../src/ai/tools/write'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

import '@univerjs/sheets-conditional-formatting/facade'

/**
 * The AI tool add_conditional_format against a real Univer with conditional formatting loaded.
 * Univer 1.6.3's generic builder (newConditionalFormattingRule()) has no setRanges; the tool
 * called it first and every rule failed.
 */
let engine: HeadlessEngine
let ctx: ToolContext
const UNIT = 'ai-cf'

interface Rule { ranges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }>; rule: { type: string; subType?: string; operator?: string; value?: unknown; style?: { bg?: { rgb?: string }; cl?: { rgb?: string } } } }

const rules = (): Rule[] => (engine.univerAPI.getActiveWorkbook()!.getSheetByName('Data') as unknown as { getConditionalFormattingRules(): Rule[] }).getConditionalFormattingRules()

beforeEach(() => {
  engine = createHeadlessEngine({
    workbook: { id: UNIT, sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data', rowCount: 100, columnCount: 10 } } },
    plugins: [UniverSheetsConditionalFormattingPlugin],
  })
  ctx = { univerAPI: engine.univerAPI }
  ;(engine.univerAPI as unknown as { _injector: Injector })._injector.get(IUniverInstanceService).focusUnit(UNIT)
})
afterEach(() => engine.dispose())

describe('add_conditional_format (AI tool) on a real Univer', () => {
  it('adds a highlight rule on the range with the chosen colours', async () => {
    const [outcome] = await applyChanges(ctx, [prepareChange(ctx, 'cf1', 'add_conditional_format', { range: 'Data!B2:B10', rule: 'greater_than', value: '100', fill_color: '#ffeb9c', font_color: '#9c5700' })])
    expect(outcome).toMatchObject({ ok: true })
    expect(rules()).toHaveLength(1)
    const [rule] = rules()
    expect(rule.ranges).toEqual([{ startRow: 1, endRow: 9, startColumn: 1, endColumn: 1 }])
    expect(rule.rule).toMatchObject({ type: 'highlightCell', subType: 'number', operator: 'greaterThan', value: 100 })
    // Univer stores the builder's colours as rgb().
    expect(rule.rule.style?.bg?.rgb).toBe('rgb(255,235,156)')
    expect(rule.rule.style?.cl?.rgb).toBe('rgb(156,87,0)')
  })

  it('adds colour scales, data bars, text and duplicate rules', async () => {
    await applyChanges(ctx, [
      prepareChange(ctx, 'a', 'add_conditional_format', { range: 'Data!C2:C20', rule: 'color_scale' }),
      prepareChange(ctx, 'b', 'add_conditional_format', { range: 'Data!D2:D20', rule: 'data_bar' }),
      prepareChange(ctx, 'c', 'add_conditional_format', { range: 'Data!A2:A20', rule: 'text_contains', value: 'late' }),
      prepareChange(ctx, 'd', 'add_conditional_format', { range: 'Data!E2:E20', rule: 'duplicate_values' }),
    ])
    const byColumn = rules().map((r) => [r.ranges[0].startColumn, r.rule.type, r.rule.subType ?? null] as const).sort((a, b) => a[0] - b[0])
    expect(byColumn).toEqual([[0, 'highlightCell', 'text'], [2, 'colorScale', null], [3, 'dataBar', null], [4, 'highlightCell', 'duplicateValues']])
  })

  it('the colour-scale chain the sensitivity grid uses (src/finance/scenarios/service.ts) sets ranges after the rule', () => {
    const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetByName('Data') as unknown as {
      newConditionalFormattingRule(): { setRanges?: unknown; setColorScale(points: unknown[]): { setRanges(r: unknown[]): { build(): unknown } } }
      addConditionalFormattingRule(rule: unknown): unknown
    }
    // The generic builder has no setRanges in Univer 1.6.3 (why the AI tool failed).
    expect(sheet.newConditionalFormattingRule().setRanges).toBeUndefined()
    const range = { startRow: 2, endRow: 6, startColumn: 2, endColumn: 6 }
    sheet.addConditionalFormattingRule(sheet.newConditionalFormattingRule().setColorScale([
      { index: 0, color: '#2166ac', value: { type: 'min' } },
      { index: 1, color: '#f7f7f7', value: { type: 'percentile', value: 50 } },
      { index: 2, color: '#b2182b', value: { type: 'max' } },
    ]).setRanges([range]).build())
    expect(rules().map((r) => [r.rule.type, r.ranges])).toEqual([['colorScale', [range]]])
  })
})
