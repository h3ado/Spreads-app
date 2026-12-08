import { readdirSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { FIXTURES, importFixture, roundTrip } from './helpers'

const names = readdirSync(FIXTURES).filter((name) => /\.(xlsx|xlsm)$/.test(name) && !name.startsWith('encrypted'))

describe('every fixture', () => {
  it.each(names)('%s imports, exports and imports again', async (name) => {
    const first = await importFixture(name)
    expect(first.workbook.sheetOrder?.length).toBeGreaterThan(0)
    const second = await roundTrip(first)
    expect(second.workbook.sheetOrder?.length).toBe(first.workbook.sheetOrder?.length)
  })
})
