import { describe, expect, it } from 'vitest'
import { cellDataFor, editorSeed, inputModeFor, MAX_CELL_CHARS, numberText, parseEditorInput } from '../../src/phone/editor-value'
import { pinchZoom } from '../../src/phone/gestures'

describe('editor sheet: starting text and keyboard', () => {
  it('a formula cell shows its formula with the text keyboard', () => {
    expect(editorSeed({ value: 84, formula: '=B2*2' })).toEqual({ text: '=B2*2', inputMode: 'text', isFormula: true })
  })

  it('a number cell asks for the number keyboard', () => {
    expect(editorSeed({ value: 42 })).toEqual({ text: '42', inputMode: 'decimal', isFormula: false })
    expect(editorSeed({ value: 0.1 + 0.2 }).text).toBe('0.3')
    expect(editorSeed({ value: -1.5e-7 }).text).toBe('-1.5e-7')
  })

  it('text, booleans and empty cells', () => {
    expect(editorSeed({ value: 'hello' })).toEqual({ text: 'hello', inputMode: 'text', isFormula: false })
    expect(editorSeed({ value: true }).text).toBe('TRUE')
    expect(editorSeed({ value: null })).toEqual({ text: '', inputMode: 'text', isFormula: false })
    expect(editorSeed({ value: undefined, formula: '' }).text).toBe('')
  })

  it('text that would read back as a number or formula keeps an apostrophe, so Done changes nothing', () => {
    expect(editorSeed({ value: '007' }).text).toBe("'007")
    expect(editorSeed({ value: '=not a formula' }).text).toBe("'=not a formula")
    expect(editorSeed({ value: 'TRUE' }).text).toBe("'TRUE")
    expect(parseEditorInput(editorSeed({ value: '007' }).text)).toEqual({ kind: 'text', value: '007' })
  })

  it('numberText keeps 15 significant digits', () => {
    expect(numberText(1 / 3)).toBe('0.333333333333333')
    expect(numberText(123456789)).toBe('123456789')
  })

  it('the keyboard follows what is typed in a number cell', () => {
    expect(inputModeFor('', 'decimal')).toBe('decimal')
    expect(inputModeFor('12.5', 'decimal')).toBe('decimal')
    expect(inputModeFor('-', 'decimal')).toBe('decimal')
    expect(inputModeFor('abc', 'decimal')).toBe('text')
    expect(inputModeFor('=A1', 'decimal')).toBe('text')
    expect(inputModeFor('12', 'text')).toBe('decimal')
  })
})

describe('editor sheet: what Done writes', () => {
  it('formulas', () => {
    expect(parseEditorInput('=SUM(A1:A3)')).toEqual({ kind: 'formula', formula: '=SUM(A1:A3)' })
    expect(parseEditorInput('  =A1 ')).toEqual({ kind: 'text', value: '  =A1 ' })
    expect(parseEditorInput('=A1 ')).toEqual({ kind: 'formula', formula: '=A1' })
    expect(parseEditorInput('=')).toEqual({ kind: 'text', value: '=' })
  })

  it('numbers: sign, decimals, grouping, exponent, percent', () => {
    expect(parseEditorInput('42')).toEqual({ kind: 'number', value: 42 })
    expect(parseEditorInput(' -3.5 ')).toEqual({ kind: 'number', value: -3.5 })
    expect(parseEditorInput('+.5')).toEqual({ kind: 'number', value: 0.5 })
    expect(parseEditorInput('1,234,567.89')).toEqual({ kind: 'number', value: 1234567.89 })
    expect(parseEditorInput('1e3')).toEqual({ kind: 'number', value: 1000 })
    expect(parseEditorInput('12.3%')).toEqual({ kind: 'number', value: 0.123 })
    expect(parseEditorInput('007')).toEqual({ kind: 'number', value: 7 })
  })

  it('things that look a little like numbers stay text', () => {
    expect(parseEditorInput('1,23')).toEqual({ kind: 'text', value: '1,23' })
    expect(parseEditorInput('12 apples')).toEqual({ kind: 'text', value: '12 apples' })
    expect(parseEditorInput('-')).toEqual({ kind: 'text', value: '-' })
    expect(parseEditorInput('%')).toEqual({ kind: 'text', value: '%' })
    expect(parseEditorInput('1.2.3')).toEqual({ kind: 'text', value: '1.2.3' })
    expect(parseEditorInput('Infinity')).toEqual({ kind: 'text', value: 'Infinity' })
    expect(parseEditorInput('0x10')).toEqual({ kind: 'text', value: '0x10' })
  })

  it('booleans, apostrophes and empty', () => {
    expect(parseEditorInput('true')).toEqual({ kind: 'boolean', value: true })
    expect(parseEditorInput('FALSE')).toEqual({ kind: 'boolean', value: false })
    expect(parseEditorInput("'42")).toEqual({ kind: 'text', value: '42' })
    expect(parseEditorInput('')).toEqual({ kind: 'empty' })
    expect(parseEditorInput('   ')).toEqual({ kind: 'empty' })
  })

  it('caps text at Excel’s 32,767 characters', () => {
    const result = parseEditorInput('x'.repeat(MAX_CELL_CHARS + 50))
    expect(result.kind).toBe('text')
    expect(result.kind === 'text' && result.value.length).toBe(MAX_CELL_CHARS)
  })

  it('Univer cell data clears what the old content left behind', () => {
    expect(cellDataFor({ kind: 'number', value: 5 })).toEqual({ v: 5, t: 2, f: null, si: null, p: null })
    expect(cellDataFor({ kind: 'formula', formula: '=1+2' })).toEqual({ f: '=1+2', si: null, p: null })
    expect(cellDataFor({ kind: 'boolean', value: true })).toEqual({ v: 1, t: 3, f: null, si: null, p: null })
    expect(cellDataFor({ kind: 'text', value: 'a' })).toEqual({ v: 'a', t: 1, f: null, si: null, p: null })
    expect(cellDataFor({ kind: 'empty' })).toEqual({ v: null, f: null, si: null, p: null })
  })
})

describe('pinch zoom', () => {
  it('scales with the fingers, in 5 % steps, between 50 and 200 %', () => {
    expect(pinchZoom(1, 100, 150)).toBe(1.5)
    expect(pinchZoom(1.15, 100, 100)).toBe(1.15)
    expect(pinchZoom(1, 100, 1000)).toBe(2)
    expect(pinchZoom(1, 100, 10)).toBe(0.5)
    expect(pinchZoom(1, 100, 103)).toBe(1.05)
    expect(pinchZoom(1.2, 0, 50)).toBe(1.2)
  })
})
