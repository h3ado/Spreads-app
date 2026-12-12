import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { readModel, type RiskModel } from '../../src/risk/model'
import { RISK_RESOURCE } from '../../src/risk/store'
import { exportWorkbook, importBytes, readParts } from './helpers'
import { readRiskPart } from '../../src/io/xlsx/risk'
import { FileReport } from '../../src/io/index'
import JSZip from 'jszip'

const model: RiskModel = {
  version: 1,
  inputs: [
    { id: 'g', cell: { sheetId: 'm', row: 1, column: 1 }, distribution: { kind: 'triangular', min: 0.02, mode: 0.05, max: 0.09 }, truncation: { lower: 0, upper: null }, label: 'Growth' },
    { id: 'c', cell: { sheetId: 'i', row: 0, column: 0 }, distribution: { kind: 'normal', mean: 100, sd: 10 } },
  ],
  outputs: [{ id: 'npv', cell: { sheetId: 'm', row: 4, column: 1 }, threshold: 0 }],
  correlations: [{ a: 'g', b: 'c', r: -0.4 }],
  trials: 2500,
  seed: 7,
  rawTrials: true,
}

function book(): Partial<IWorkbookData> {
  return {
    id: 'wb',
    name: 'Risk',
    sheetOrder: ['m', 'i'],
    sheets: {
      m: {
        id: 'm', name: 'Model', rowCount: 20, columnCount: 6,
        cellData: {
          1: { 1: { v: 0.05 } },
          2: { 1: { f: '=RISK.NORMAL(100,15)', v: 100 }, 2: { f: '=RISK.UNIFORM(0,10)*2', v: 10 } },
          4: { 1: { f: '=B2*B3', v: 5 } },
        },
      },
      i: { id: 'i', name: 'My Inputs', rowCount: 10, columnCount: 4, cellData: { 0: { 0: { v: 100 } }, 3: { 0: { f: '=RISK.PERT(1,2,6)', v: 2.5 } } } },
    },
    resources: [{ name: RISK_RESOURCE, data: JSON.stringify(model) }],
  }
}

/** Rewrites a cell's XML in an exported file, as if edited in Excel. */
async function editInExcel(bytes: Uint8Array, part: string, from: RegExp, to: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file(part)!.async('string')
  expect(xml).toMatch(from)
  zip.file(part, xml.replace(from, to))
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }))
}

describe('Monte Carlo set-up and RISK.* formulas in .xlsx', () => {
  it('writes RISK.* cells as values for Excel and keeps the set-up and formulas in a custom part', async () => {
    const report = new FileReport()
    const bytes = await exportWorkbook(book(), report)
    const parts = await readParts(bytes)
    const sheet1 = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheet1).toMatch(/<c r="B3"[^>]*><v>100<\/v><\/c>/)
    expect(sheet1).not.toContain('RISK.')
    const item = parts.paths.find((name) => /customXml\/item\d+\.xml$/.test(name) && !name.includes('Props'))!
    const part = readRiskPart(await parts.text(item)) as { model: { inputs: Array<{ cell: { sheetName: string } }> }; formulas: unknown[] }
    expect(part.model.inputs.map((input) => input.cell.sheetName)).toEqual(['Model', 'My Inputs'])
    expect(part.formulas).toEqual([
      { sheet: 'Model', cell: 'B3', formula: '=RISK.NORMAL(100,15)', value: 100 },
      { sheet: 'Model', cell: 'C3', formula: '=RISK.UNIFORM(0,10)*2', value: 10 },
      { sheet: 'My Inputs', cell: 'A4', formula: '=RISK.PERT(1,2,6)', value: 2.5 },
    ])
    const lines = report.items.map((i) => i.message)
    expect(lines.some((line) => /RISK\.\* .*mean values in Excel.*kept in the file for this app/.test(line))).toBe(true)
  })

  it('restores the set-up and the formulas on import', async () => {
    const again = await importBytes('risk.xlsx', await exportWorkbook(book()))
    const model2 = readModel(again.resource(RISK_RESOURCE))
    const ids = { Model: again.sheet('Model').id, 'My Inputs': again.sheet('My Inputs').id }
    expect(model2).toEqual({
      ...model,
      inputs: [{ ...model.inputs[0], cell: { ...model.inputs[0].cell, sheetId: ids.Model } }, { ...model.inputs[1], cell: { ...model.inputs[1].cell, sheetId: ids['My Inputs'] } }],
      outputs: [{ ...model.outputs[0], cell: { ...model.outputs[0].cell, sheetId: ids.Model } }],
    })
    expect(again.sheet('Model').cellData![2][1]).toMatchObject({ f: '=RISK.NORMAL(100,15)', v: 100 })
    expect(again.sheet('Model').cellData![2][2]).toMatchObject({ f: '=RISK.UNIFORM(0,10)*2' })
    expect(again.sheet('My Inputs').cellData![3][0]).toMatchObject({ f: '=RISK.PERT(1,2,6)' })
    expect(again.report.items.some((i) => /3 RISK\.\* formulas were restored/.test(i.message))).toBe(true)
  })

  it('keeps a value changed in Excel, with a report line', async () => {
    let bytes = await exportWorkbook(book())
    bytes = await editInExcel(bytes, 'xl/worksheets/sheet1.xml', /<c r="B3"([^>]*)><v>100<\/v><\/c>/, '<c r="B3"$1><v>120</v></c>')
    const again = await importBytes('edited.xlsx', bytes)
    expect(again.sheet('Model').cellData![2][1].f).toBeUndefined()
    expect(again.sheet('Model').cellData![2][1].v).toBe(120)
    expect(again.sheet('Model').cellData![2][2].f).toBe('=RISK.UNIFORM(0,10)*2')
    const line = again.report.items.find((i) => i.message.startsWith('Model!B3 was changed in Excel'))
    expect(line?.message).toBe('Model!B3 was changed in Excel (it held =RISK.NORMAL(100,15), shown in Excel as its mean 100); Excel\'s content was kept: the value 120')
  })
})
