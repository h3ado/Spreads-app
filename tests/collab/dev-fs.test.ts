import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { ViteDevServer } from 'vite'
import { devServerDeny } from '../../server/vite-plugin.mjs'

/**
 * The dev server serves files from the project folder; in LAN mode invited devices reach it
 * too. The collaboration store must never be among those files.
 */
describe('dev server file serving', () => {
  const root = resolve('.')
  let probeDir = ''
  let server: ViteDevServer | null = null
  let base = ''
  const saved = { COLLAB: process.env.COLLAB, COLLAB_DATA_DIR: process.env.COLLAB_DATA_DIR }

  beforeAll(async () => {
    mkdirSync(join(root, 'test-results'), { recursive: true })
    probeDir = mkdtempSync(join(root, 'test-results', 'dev-fs-'))
    // A store inside the project under another name (COLLAB_DATA_DIR), and a folder called .collab-data.
    mkdirSync(join(probeDir, 'store'))
    writeFileSync(join(probeDir, 'store', 'users.json'), '{"secret":"store"}')
    mkdirSync(join(probeDir, '.collab-data'))
    writeFileSync(join(probeDir, '.collab-data', 'users.json'), '{"secret":"dot"}')
    writeFileSync(join(probeDir, 'public.json'), '{"ok":true}')
    process.env.COLLAB = 'off'
    process.env.COLLAB_DATA_DIR = join(probeDir, 'store')
    const { createServer } = await import('vite')
    server = await createServer({ configFile: join(root, 'vite.config.ts'), logLevel: 'silent', server: { port: 0, host: '127.0.0.1', hmr: false } })
    await server.listen()
    const address = server.httpServer?.address()
    base = `http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}`
  }, 60_000)

  afterAll(async () => {
    await server?.close()
    rmSync(probeDir, { recursive: true, force: true })
    for (const [key, value] of Object.entries(saved)) {
      if (value === undefined) delete process.env[key]
      else process.env[key] = value
    }
  })

  const path = (file: string) => `/${join(probeDir, file).slice(root.length + 1).split('\\').join('/')}`

  it('refuses the collaboration store and any .collab-data folder, by path, @fs, ?raw and ?import', async () => {
    for (const file of ['store/users.json', '.collab-data/users.json']) {
      for (const url of [path(file), `${path(file)}?raw`, `${path(file)}?import`, `/@fs${encodeURI(join(probeDir, file))}`]) {
        const response = await fetch(`${base}${url}`)
        expect(response.status, url).toBe(403)
        expect(await response.text()).not.toContain('secret')
      }
    }
    // Other files are served as before.
    expect((await fetch(`${base}${path('public.json')}`)).status).toBe(200)
  })

  it('keeps Vite\'s own list and adds the store, wherever it is, and local settings', () => {
    const deny = devServerDeny('/project', '/elsewhere/store/')
    expect(deny).toEqual(expect.arrayContaining(['.env', '.env.*', '**/.git/**', '**/.collab-data/**', '/elsewhere/store/**', '/project/.claude/**']))
  })
})
