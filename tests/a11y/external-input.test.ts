import { describe, expect, it } from 'vitest'
import { type EditorSignal, isUnhandledText, KEY_GRACE_MS, meaningfulText } from '../../src/a11y/external-input'

const quiet = 10_000
const input = (over: Partial<EditorSignal> = {}): EditorSignal => ({ source: 'input', text: 'Rate', data: null, inputType: 'insertReplacementText', composing: false, msSinceKey: quiet, ...over })
const mutation = (over: Partial<EditorSignal> = {}): EditorSignal => ({ source: 'mutation', text: 'Rate', composing: false, msSinceKey: quiet, ...over })

describe('text set into the cell editor from outside the page', () => {
  it('takes an input event without data (accessibility value set, text replacement)', () => {
    expect(isUnhandledText(input())).toBe(true)
    expect(isUnhandledText(input({ inputType: '' }))).toBe(true)
    expect(isUnhandledText(input({ inputType: 'insertText', data: '' }))).toBe(true)
  })

  it('takes a DOM change with no event at all', () => {
    expect(isUnhandledText(mutation())).toBe(true)
  })

  it('leaves typing alone: input with data is Univer’s', () => {
    expect(isUnhandledText(input({ data: 'R', inputType: 'insertText', text: 'R' }))).toBe(false)
    expect(isUnhandledText(input({ data: 'Rate', inputType: 'insertReplacementText' }))).toBe(false)
  })

  it('leaves IME composition alone', () => {
    expect(isUnhandledText(input({ composing: true }))).toBe(false)
    expect(isUnhandledText(mutation({ composing: true, text: 'nihao' }))).toBe(false)
    expect(isUnhandledText(input({ inputType: 'insertCompositionText' }))).toBe(false)
  })

  it('leaves paste, drop, undo/redo, deletions and Enter alone', () => {
    for (const inputType of ['insertFromPaste', 'insertFromDrop', 'historyUndo', 'historyRedo', 'deleteContentBackward', 'deleteByCut', 'insertParagraph', 'insertLineBreak', 'formatBold']) {
      expect(isUnhandledText(input({ inputType })), inputType).toBe(false)
    }
  })

  it('leaves changes right after a key, paste, cut or drop event to Univer', () => {
    expect(isUnhandledText(mutation({ msSinceKey: 0 }))).toBe(false)
    expect(isUnhandledText(mutation({ msSinceKey: KEY_GRACE_MS - 1 }))).toBe(false)
    // A data-less input is never typing, so it is taken even right after a key.
    expect(isUnhandledText(input({ msSinceKey: 5 }))).toBe(true)
    expect(isUnhandledText(mutation({ msSinceKey: KEY_GRACE_MS }))).toBe(true)
  })

  it('ignores an empty editor, line ends and zero-width characters', () => {
    expect(isUnhandledText(mutation({ text: '' }))).toBe(false)
    expect(isUnhandledText(input({ text: '\r\n' }))).toBe(false)
    expect(isUnhandledText(mutation({ text: '\u200b\ufeff' }))).toBe(false)
    expect(meaningfulText('Ra\u200bte\r\n')).toBe('Rate')
  })
})
