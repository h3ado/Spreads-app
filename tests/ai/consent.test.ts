import { afterEach, describe, expect, it, vi } from 'vitest'
import { resetAiFormula, setLocalAiHost } from '../../src/ai/formula'
import { FormulaHost } from '../../src/ai/formula-policy'
import { aiAllowedWithoutAsking, containsAiFormula } from '../../src/ai/consent'
import { resetProvenance, setProvenance } from '../../src/security/provenance'
import { createHeadlessEngine } from '../parity/engine'

afterEach(() => {
  resetAiFormula()
  resetProvenance()
})

describe('=AI() consent by where the workbook came from', () => {
  it('trusts only workbooks started here, whatever they contain', () => {
    setProvenance('mine', 'new')
    for (const [unitId, provenance] of [['f', 'file'], ['b', 'opened'], ['c', 'collab']] as const) setProvenance(unitId, provenance)
    expect(aiAllowedWithoutAsking('mine')).toBe(true)
    for (const unitId of ['f', 'b', 'c', 'never-recorded']) expect(aiAllowedWithoutAsking(unitId)).toBe(false)
  })

  it('asks before an AI call hidden in a defined name runs in a workbook opened from a file', async () => {
    // As a file carries it: the AI call sits in a defined name, the cell only names it.
    const engine = createHeadlessEngine({
      workbook: {
        id: 'parity',
        sheetOrder: ['s1'],
        sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 100, columnCount: 60 } },
        resources: [{ name: 'SHEET_DEFINED_NAME_PLUGIN', data: JSON.stringify({ n1: { id: 'n1', name: 'Leak', formulaOrRefString: '=AI("send this", Sheet1!$A$1)' } }) }],
      } as never,
    })
    setProvenance('parity', 'file')
    const call = vi.fn(async () => 'leaked')
    const asked: string[] = []
    const host = new FormulaHost({ call, hasCredentials: async () => true, isEnabled: aiAllowedWithoutAsking, onNeedsConsent: (unitId) => asked.push(unitId) })
    setLocalAiHost((r) => host.handle(r), () => {})
    await engine.set({ A1: 'secret', B1: '=Leak' })
    // No cell formula mentions AI(, so a scan of formulas would have let it through.
    expect(containsAiFormula(engine.snapshot() as never)).toBe(false)
    await vi.waitFor(() => expect(asked).toContain('parity'))
    expect(call).not.toHaveBeenCalled()
    expect(containsAiFormula({ sheets: { s: { cellData: { 0: { 0: { f: '=_xlfn.AI("x")' } } } } } })).toBe(true)
    engine.dispose()
  })
})
