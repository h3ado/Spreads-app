// The data-folder rule of the desktop app (electron/data-folder.cjs): --user-data-dir wins, then the
// legacy "Spreadsheet" folder when it exists, then Electron's default. The packed app is checked in
// scripts/packed-smoke.mjs.
import { describe, expect, it } from 'vitest'
import { legacyUserData, LEGACY_FOLDER } from '../../electron/data-folder.cjs'

const appData = '/Users/someone/Library/Application Support'
const legacy = `${appData}/${LEGACY_FOLDER}`

describe('desktop data folder', () => {
  it('keeps an override even when the legacy folder exists', () => {
    expect(legacyUserData({ hasOverride: true, appData, exists: () => true })).toBeNull()
  })
  it('uses the legacy folder when it exists and there is no override', () => {
    const asked: string[] = []
    expect(legacyUserData({ hasOverride: false, appData, exists: (dir) => (asked.push(dir), dir === legacy) })).toBe(legacy)
    expect(asked).toEqual([legacy])
  })
  it("keeps Electron's default when there is no legacy folder", () => {
    expect(legacyUserData({ hasOverride: false, appData, exists: () => false })).toBeNull()
  })
  it('never looks at the disk when there is an override', () => {
    let looked = false
    legacyUserData({ hasOverride: true, appData, exists: () => (looked = true) })
    expect(looked).toBe(false)
  })
})
