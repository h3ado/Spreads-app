import { describe, expect, it } from 'vitest'
import { appLocale } from '../../src/app/locale'
import { shouldCloseOnEscape } from '../../src/app/use-escape'

describe('workbook locale', () => {
  it('uses English when the data names none, or carries the zhCN default earlier files saved', () => {
    expect(appLocale({})).toBe('enUS')
    expect(appLocale({ locale: 'zhCN' as never })).toBe('enUS')
    expect(appLocale({ locale: 'frFR' as never })).toBe('frFR')
  })
})

// A stand-in for a DOM element: inside a dialog or not, a text field or not.
const element = (opts: { inDialog: boolean; field?: boolean; editable?: boolean }) => ({
  closest: (selector: string) => (selector === '[role="dialog"]' && opts.inDialog ? {} : null),
  matches: (selector: string) => !!opts.field && selector.includes('input'),
  isContentEditable: !!opts.editable,
})

describe('Esc closes dialogs opened from the ribbon', () => {
  it('closes when focus is on the grid (outside the dialog)', () => {
    expect(shouldCloseOnEscape({ key: 'Escape', defaultPrevented: false, target: element({ inDialog: false, editable: true }) as never })).toBe(true)
  })
  it('closes from a button inside the dialog', () => {
    expect(shouldCloseOnEscape({ key: 'Escape', defaultPrevented: false, target: element({ inDialog: true }) as never })).toBe(true)
  })
  it('leaves Esc to a text field inside the dialog', () => {
    expect(shouldCloseOnEscape({ key: 'Escape', defaultPrevented: false, target: element({ inDialog: true, field: true }) as never })).toBe(false)
    expect(shouldCloseOnEscape({ key: 'Escape', defaultPrevented: false, target: element({ inDialog: true, editable: true }) as never })).toBe(false)
  })
  it('ignores other keys, handled Esc and IME composition', () => {
    expect(shouldCloseOnEscape({ key: 'Enter', defaultPrevented: false, target: null })).toBe(false)
    expect(shouldCloseOnEscape({ key: 'Escape', defaultPrevented: true, target: null })).toBe(false)
    expect(shouldCloseOnEscape({ key: 'Escape', defaultPrevented: false, isComposing: true, target: null })).toBe(false)
  })
})
