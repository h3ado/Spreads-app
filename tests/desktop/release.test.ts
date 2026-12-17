// The one-command Mac release (scripts/release-mac.mjs, scripts/lib/release.mjs), the install
// script (scripts/install-mac.mjs) and the "newer build" check (electron/newer-build.cjs).
import { execFileSync, spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { isNewerBuild, newerInstalledBuild, readBuildInfo } from '../../electron/newer-build.cjs'
import { buildInfo, bumpVersion, changesMarkdown, checklistText, parseReleaseArgs, sha256File, sha256Sums } from '../../scripts/lib/release.mjs'
import { installApp } from '../../scripts/install-mac.mjs'

const temps: string[] = []
const temp = () => {
  const dir = mkdtempSync(join(tmpdir(), 'spreads-release-test-'))
  temps.push(dir)
  return dir
}
afterEach(() => {
  for (const dir of temps.splice(0)) rmSync(dir, { recursive: true, force: true })
})

const info = (over: Partial<{ version: string, commit: string | null, date: string, dirty: boolean }> = {}) => ({ version: '0.1.0', commit: 'abc1234', date: '2026-12-16T10:00:00.000Z', dirty: false, ...over })

describe('release options and version', () => {
  it('reads --bump and --skip-tests and refuses anything else', () => {
    expect(parseReleaseArgs([])).toEqual({ bump: null, skipTests: false })
    expect(parseReleaseArgs(['--bump', 'patch', '--skip-tests'])).toEqual({ bump: 'patch', skipTests: true })
    expect(parseReleaseArgs(['--bump=minor'])).toEqual({ bump: 'minor', skipTests: false })
    expect(() => parseReleaseArgs(['--bump', 'major'])).toThrow(/patch or minor/)
    expect(() => parseReleaseArgs(['--bump'])).toThrow(/patch or minor/)
    expect(() => parseReleaseArgs(['--fast'])).toThrow(/Unknown option/)
  })
  it('bumps patch and minor versions', () => {
    expect(bumpVersion('0.1.0', 'patch')).toBe('0.1.1')
    expect(bumpVersion('0.1.9', 'minor')).toBe('0.2.0')
    expect(bumpVersion('1.2.3-beta.1', 'patch')).toBe('1.2.4')
    expect(() => bumpVersion('one', 'patch')).toThrow()
  })
})

describe('build stamp', () => {
  it('has the agreed shape { version, commit, date, dirty }', () => {
    const stamp = buildInfo(process.cwd(), '9.9.9', new Date('2026-12-16T12:00:00Z'))
    expect(Object.keys(stamp)).toEqual(['version', 'commit', 'date', 'dirty'])
    expect(stamp.version).toBe('9.9.9')
    expect(stamp.date).toBe('2026-12-16T12:00:00.000Z')
    expect(typeof stamp.dirty).toBe('boolean')
    expect(stamp.commit === null || /^[0-9a-f]{7,}$/.test(stamp.commit)).toBe(true)
  })
  it('has no commit and is clean outside git', () => {
    const stamp = buildInfo(temp(), '1.0.0')
    expect(stamp.commit).toBeNull()
    expect(stamp.dirty).toBe(false)
  })
})

describe('release files', () => {
  it('writes the changes since the previous tag, or the last commits without one', () => {
    const commits = [{ hash: 'abc1234', subject: 'Desktop: one-command release' }]
    const withTag = changesMarkdown({ version: '0.1.1', info: info(), since: 'v0.1.0', commits })
    expect(withTag).toContain('# Spreads 0.1.1')
    expect(withTag).toContain('## Changes since v0.1.0')
    expect(withTag).toContain('- Desktop: one-command release (abc1234)')
    expect(withTag).not.toContain('skip-tests')
    const noTag = changesMarkdown({ version: '0.1.0', info: info({ dirty: true }), since: null, commits: [], skippedTests: true })
    expect(noTag).toContain('## Last 50 changes (no earlier release tag)')
    expect(noTag).toContain('with uncommitted changes')
    expect(noTag).toContain('--skip-tests')
    expect(noTag).toContain('- No changes.')
  })
  it('writes SHA256SUMS.txt that shasum can check', async () => {
    const dir = temp()
    writeFileSync(join(dir, 'a.zip'), 'hello')
    const sums = sha256Sums([{ name: 'a.zip', sha256: await sha256File(join(dir, 'a.zip')) }])
    expect(sums).toBe('2cf24dba5fb0a30e26e83b2ac5b9e29e1b161e5c1fa7425e73043362938b9824  a.zip\n')
    writeFileSync(join(dir, 'SHA256SUMS.txt'), sums)
    expect(spawnSync('shasum', ['-a', '256', '-c', 'SHA256SUMS.txt'], { cwd: dir }).status).toBe(0)
  })
  it('lists every hand check in the checklist', () => {
    const text = checklistText({ version: '0.1.0', info: info() })
    for (const needle of ['right-click', '.sheet', 'Spreads Safe Storage', 'Always Allow', 'Test button', 'unsaved', 'Dock menu', 'About', 'offline']) expect(text).toContain(needle)
    expect(text).toContain('abc1234')
  })
})

describe('newer build in /Applications', () => {
  it('reads only well-formed stamps', () => {
    expect(readBuildInfo('x', () => JSON.stringify(info()))).toEqual(info())
    expect(readBuildInfo('x', () => '{"version":"1.0.0"}')).toBeNull()
    expect(readBuildInfo('x', () => 'not json')).toBeNull()
    expect(readBuildInfo('x', () => { throw new Error('missing') })).toBeNull()
  })
  it('compares version first, then the build date for a different build', () => {
    expect(isNewerBuild(info(), info({ version: '0.1.1', date: '2026-01-01T00:00:00Z' }))).toBe(true)
    expect(isNewerBuild(info({ version: '0.2.0' }), info({ version: '0.1.9', date: '2027-01-01T00:00:00Z' }))).toBe(false)
    expect(isNewerBuild(info(), info({ commit: 'def5678', date: '2026-12-17T00:00:00Z' }))).toBe(true)
    expect(isNewerBuild(info(), info({ date: '2026-12-17T00:00:00Z' }))).toBe(false) // same clean commit
    expect(isNewerBuild(info({ dirty: true }), info({ dirty: true, date: '2026-12-17T00:00:00Z' }))).toBe(true)
    expect(isNewerBuild(info({ commit: 'def5678' }), info({ date: '2026-12-01T00:00:00Z' }))).toBe(false)
  })
  it('shows a notice only to a copy that is not the installed one', () => {
    const files: Record<string, string> = {
      '/repo/release/mac-arm64/Spreads.app/Contents/Resources/app.asar/build-info.json': JSON.stringify(info()),
      '/Applications/Spreads.app/Contents/Resources/app.asar/build-info.json': JSON.stringify(info({ version: '0.1.1', commit: 'def5678' })),
    }
    const read = (file: string) => {
      if (!(file in files)) throw new Error('missing')
      return files[file]
    }
    const appRoot = '/repo/release/mac-arm64/Spreads.app/Contents/Resources/app.asar'
    const notice = newerInstalledBuild({ appRoot, exePath: '/repo/release/mac-arm64/Spreads.app/Contents/MacOS/Spreads', read })
    expect(notice?.title).toMatch(/newer build/)
    expect(notice?.body).toContain('0.1.1 (def5678)')
    expect(newerInstalledBuild({ appRoot: '/Applications/Spreads.app/Contents/Resources/app.asar', exePath: '/Applications/Spreads.app/Contents/MacOS/Spreads', read })).toBeNull()
    expect(newerInstalledBuild({ appRoot: '/dev-checkout', exePath: '/x/Electron', read })).toBeNull() // no stamp in development
  })
})

describe('install script', () => {
  /** A stand-in app bundle with an executable and a version. */
  function fakeApp(dir: string, version: string) {
    const app = join(dir, 'Spreads.app')
    mkdirSync(join(app, 'Contents', 'MacOS'), { recursive: true })
    writeFileSync(join(app, 'Contents', 'MacOS', 'Spreads'), '#!/bin/sh\nsleep 30\n', { mode: 0o755 })
    writeFileSync(join(app, 'Contents', 'version.txt'), version)
    return app
  }
  const quiet = { log: () => {} }

  it('installs into an empty folder, then replaces the old copy and drops the previous one', () => {
    const target = temp()
    installApp({ source: fakeApp(temp(), 'one'), target, ...quiet })
    expect(readFileSync(join(target, 'Spreads.app', 'Contents', 'version.txt'), 'utf8')).toBe('one')
    installApp({ source: fakeApp(temp(), 'two'), target, ...quiet })
    expect(readFileSync(join(target, 'Spreads.app', 'Contents', 'version.txt'), 'utf8')).toBe('two')
    expect(existsSync(join(target, 'Spreads (previous).app'))).toBe(false)
    expect(execFileSync('ls', ['-A', target], { encoding: 'utf8' }).trim()).toBe('Spreads.app')
  })
  it('refuses while the installed copy is running and leaves it in place', async () => {
    const target = temp()
    installApp({ source: fakeApp(temp(), 'one'), target, ...quiet })
    const { spawn } = await import('node:child_process')
    const running = spawn(join(target, 'Spreads.app', 'Contents', 'MacOS', 'Spreads'), [], { stdio: 'ignore' })
    try {
      await new Promise((r) => setTimeout(r, 300))
      expect(() => installApp({ source: fakeApp(temp(), 'two'), target, ...quiet })).toThrow(/running/)
      expect(readFileSync(join(target, 'Spreads.app', 'Contents', 'version.txt'), 'utf8')).toBe('one')
    } finally {
      running.kill('SIGKILL')
    }
  })
  it('puts the previous copy back when the swap fails', () => {
    const target = temp()
    installApp({ source: fakeApp(temp(), 'one'), target, ...quiet })
    expect(() => installApp({ source: fakeApp(temp(), 'two'), target, ...quiet, beforeSwap: () => { throw new Error('disk full') } })).toThrow(/disk full/)
    expect(readFileSync(join(target, 'Spreads.app', 'Contents', 'version.txt'), 'utf8')).toBe('one')
    expect(execFileSync('ls', ['-A', target], { encoding: 'utf8' }).trim()).toBe('Spreads.app')
  })
  it('refuses a missing source or target folder', () => {
    expect(() => installApp({ source: join(temp(), 'Nope.app'), target: temp(), ...quiet })).toThrow(/desktop:pack|release:mac/)
    expect(() => installApp({ source: fakeApp(temp(), 'one'), target: join(temp(), 'missing'), ...quiet })).toThrow(/does not exist/)
  })
})
