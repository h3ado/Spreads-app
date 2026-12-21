import { describe, expect, it } from 'vitest'
import * as core from '../../electron/core.cjs'
import { fileNameProblem, withSheetExtension } from '../../src/app/file-name'

describe('the new name in File › Rename…', () => {
  it('adds .sheet once and trims', () => {
    expect(withSheetExtension(' Budget 2027 ')).toBe('Budget 2027.sheet')
    expect(withSheetExtension('Budget.Sheet')).toBe('Budget.Sheet')
  })
  it('agrees with the desktop shell on what can be used', () => {
    for (const name of ['Budget', 'Q1 final.sheet', 'résumé (2)', 'a.b.c', '../x', 'a/b', 'a:b', '.hidden', '.sheet', '', '   ', 'bad\u202ename', 'x'.repeat(194), 'x'.repeat(195)]) {
      expect(fileNameProblem(name) === null, name).toBe(core.workbookFileName(name) !== null)
    }
  })
  it('explains each problem', () => {
    expect(fileNameProblem('')).toMatch(/Type a name/)
    expect(fileNameProblem('a/b')).toMatch(/cannot contain/)
    expect(fileNameProblem('.x')).toMatch(/dot/)
  })
})
