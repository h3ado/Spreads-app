import { describe, expect, it } from 'vitest'
import { TERMINAL_DOWN, TERMINAL_UP } from '../../src/workbook/terminal-colors'
import { terminalNumberColor } from '../../src/workbook/terminal-numbers'

describe('Terminal theme: green up, red down', () => {
  it('colours numbers above zero green and below zero red', () => {
    expect(terminalNumberColor(1.23, null)).toBe(TERMINAL_UP)
    expect(terminalNumberColor(-0.005, undefined)).toBe(TERMINAL_DOWN)
  })
  it('leaves zero, text, booleans, empty cells and cells with their own colour alone', () => {
    for (const v of [0, -0, 'AAPL', true, null, undefined, Number.NaN, Number.POSITIVE_INFINITY]) expect(terminalNumberColor(v, null)).toBeNull()
    expect(terminalNumberColor(5, '#123456')).toBeNull()
  })
})
