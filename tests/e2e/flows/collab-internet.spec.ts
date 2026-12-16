import { type ChildProcess, spawn } from 'node:child_process'
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { cellValue, expect, expectCell, openUser, setValues, test, typeInCell } from '../fixtures'

/**
 * Internet collaboration (src/collab/relay, server/relay, server/collab/relay-proxy.mjs): the
 * relay runs as `scripts/relay.mjs` on loopback (its own port and data folder), Ann shares
 * through Share… › Internet, Bob joins from the other origin with the edit link, Vic with the
 * view link. Both pages reach the relay only through the app's own server.
 *
 *   a) live editing of cells and a finance feature (scenarios) through the relay; the relay's
 *      stored files never contain a cell value (a unique marker) or a name;
 *   b) the view-only link cannot edit (and a relay new to this computer is confirmed first);
 *   c) Rotate link moves Bob to the new room and the old link stops working;
 *   d) Stop sharing disconnects everyone and deletes the room.
 */

type Win = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

let relay: ChildProcess | null = null
let relayUrl = ''
let dataDir = ''

test.beforeAll(async () => {
  dataDir = mkdtempSync(join(tmpdir(), 'sheet-e2e-relay-'))
  relay = spawn(process.execPath, ['scripts/relay.mjs'], {
    env: { ...process.env, RELAY_HOST: '127.0.0.1', RELAY_PORT: '0', RELAY_DATA_DIR: dataDir, RELAY_OPEN_ROOMS: '1' },
    stdio: ['ignore', 'pipe', 'pipe'],
  })
  relayUrl = await new Promise<string>((resolve, reject) => {
    let out = ''
    relay!.stdout!.on('data', (chunk) => {
      out += String(chunk)
      const match = /listening on (ws:\/\/127\.0\.0\.1:\d+)/.exec(out)
      if (match) resolve(match[1])
    })
    relay!.once('exit', (code) => reject(new Error(`relay exited (${code}): ${out}`)))
    setTimeout(() => reject(new Error(`relay did not start: ${out}`)), 15_000)
  })
})

test.afterAll(async () => {
  if (relay?.pid) {
    const exited = new Promise((resolve) => relay!.once('exit', resolve))
    relay.kill('SIGTERM')
    await exited
  }
  relay = null
  rmSync(dataDir, { recursive: true, force: true })
})

/** Every stored file of the relay, as text. */
function relayFiles(dir = dataDir): string {
  let out = ''
  for (const name of readdirSync(dir)) {
    const path = join(dir, name)
    out += statSync(path).isDirectory() ? relayFiles(path) : `${readFileSync(path, 'utf8')}\n`
  }
  return out
}

async function signInAsGuest(page: Page, name: string) {
  const signIn = page.getByRole('dialog', { name: 'Sign in to collaborate' })
  await expect(signIn).toBeVisible()
  await signIn.getByLabel('Name').fill(name)
  await signIn.getByRole('button', { name: 'Continue' }).click()
  await expect(signIn).toBeHidden()
}

/** Ann shares the open workbook through Share… › Internet; returns the edit and view links. */
async function shareOnInternet(ann: Page, name: string): Promise<{ edit: string; view: string }> {
  await ann.getByRole('button', { name: 'Share…' }).click()
  await signInAsGuest(ann, 'Ann')
  const dialog = ann.getByRole('dialog', { name: 'Share workbook' })
  await dialog.getByRole('tab', { name: 'Internet (your own relay server)' }).click()
  await dialog.getByLabel('Relay server address').fill(relayUrl)
  // Already the saved relay (an earlier test on this server): the button says so.
  const save = dialog.getByRole('button', { name: /^Saved?$/ })
  if ((await save.textContent()) === 'Save') await save.click()
  await expect(dialog.getByRole('button', { name: 'Saved' })).toBeVisible()
  await dialog.getByLabel('Internet workbook name').fill(name)
  await dialog.getByRole('button', { name: 'Share on the internet' }).click()
  const manage = ann.getByRole('dialog', { name: `Share “${name}”` })
  await expect(manage.getByTestId('relay-encryption')).toContainText('End-to-end encrypted; the relay cannot read this workbook.')
  await expect(manage.getByTestId('relay-connection')).toHaveText('Connected')
  const edit = await manage.getByTestId('relay-edit-link').inputValue()
  await manage.getByRole('tab', { name: 'View-only link' }).click()
  const view = await manage.getByTestId('relay-view-link').inputValue()
  await expect(manage.getByRole('img', { name: 'QR code of the share link' })).toBeVisible()
  await manage.getByRole('button', { name: 'Done' }).click()
  for (const link of [edit, view]) {
    expect(new URL(link).search).toBe('')
    expect(new URL(link).hash).toMatch(/^#relay=.*&room=[0-9a-f]{32}&t=[\w-]{43}&k=[\w-]{43}$/)
  }
  return { edit, view }
}

/** A link opened from the other origin (another user: other cookies and storage). */
const onOtherOrigin = (link: string) => {
  const url = new URL(link.replace('//localhost:', '//127.0.0.1:'))
  return { origin: url.origin, path: url.pathname + url.hash }
}

const syncState = (page: Page) => page.evaluate(() => {
  const s = (window as unknown as Win).__collab.state.status
  return s ? { connection: s.connection as string, waiting: s.waiting as number, rev: s.rev as number } : null
})

async function settled(a: Page, b: Page): Promise<void> {
  await expect.poll(async () => {
    const [x, y] = [await syncState(a), await syncState(b)]
    return !!x && !!y && x.connection === 'connected' && y.connection === 'connected' && x.waiting === 0 && y.waiting === 0 && x.rev === y.rev
  }, { timeout: 30_000 }).toBe(true)
  const hash = (page: Page) => page.evaluate(() => (window as unknown as Win).__collab.debug().replica.hash() as string)
  await expect.poll(async () => (await hash(a)) === (await hash(b)), { timeout: 15_000 }).toBe(true)
}

/** Every URL a page requested (HTTP and WebSocket), to check that no key or token ever leaves in one. */
function recordUrls(page: Page): string[] {
  const urls: string[] = []
  page.on('request', (request) => urls.push(request.url()))
  page.on('websocket', (ws) => urls.push(ws.url()))
  return urls
}

function secretsOf(link: string): string[] {
  const params = new URLSearchParams(new URL(link).hash.slice(1))
  return [params.get('t')!, params.get('k')!]
}

test('internet collaboration: two users edit cells and scenarios through the relay; the relay stores no plaintext; no URL carries a key', async ({ app: ann, browser }) => {
  test.setTimeout(180_000)
  const annUrls = recordUrls(ann)
  const marker = `MARKER-${Date.now().toString(36)}-PLAINTEXT`
  await typeInCell(ann, 'A1', marker)
  const links = await shareOnInternet(ann, 'Internet model')
  await expect(ann.getByTestId('collab-status')).toHaveText(/Connected/)

  const { origin, path } = onOtherOrigin(links.edit)
  const bob = await openUser(browser, origin, path)
  const bobUrls = recordUrls(bob.page)
  try {
    await signInAsGuest(bob.page, 'Bob')
    await expect(bob.page.getByTestId('collab-status')).toHaveText(/Connected/)
    // The key left the address bar as soon as the link was read.
    expect(await bob.page.evaluate(() => location.hash)).toMatch(/^#doc=r-[0-9a-f]{32}$/)
    await expectCell(bob.page, 'A1', marker)

    // Cells both ways.
    await typeInCell(bob.page, 'B2', '42')
    await expectCell(ann, 'B2', 42)
    await typeInCell(ann, 'C3', '=B2*2')
    await expectCell(bob.page, 'C3', 84)
    await expect(ann.getByLabel('People in this workbook')).toContainText('B')
    await expect(ann.getByLabel('People in this workbook').locator('[title*="not verified"]')).toHaveCount(1)

    // A finance feature: scenarios made by Ann drive Bob's outputs; Bob's change reaches Ann.
    await setValues(ann, 'E1', [['Growth rate', 0.05], ['Revenue', 100], ['Next year', '=F2*(1+F1)']])
    await ann.evaluate(async () => {
      const s = (window as unknown as Win).__scenarios
      await s.createSet(['F1'])
      await s.setValues({ Growth_rate: { Bull: 0.2, Bear: 0.01 } })
      await s.insertBlock()
      await s.linkInputs()
    })
    await expect.poll(() => cellValue(bob.page, 'F3', 'Sheet1')).toBeCloseTo(105, 6)
    await settled(ann, bob.page)
    await ann.evaluate(() => (window as unknown as Win).__scenarios.switchTo('Bull'))
    await expect.poll(() => cellValue(bob.page, 'F3', 'Sheet1')).toBeCloseTo(120, 6)
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__scenarios.active())).toBe('Bull')
    await bob.page.evaluate(() => (window as unknown as Win).__scenarios.setValues({ Growth_rate: { Bull: 0.3 } }))
    await expect.poll(() => cellValue(ann, 'F3', 'Sheet1')).toBeCloseTo(130, 6)
    await settled(ann, bob.page)
    expect(await bob.page.evaluate(() => (window as unknown as Win).__collab.debug().relay.adapter.stats)).toEqual({ rejectedTamper: 0, rejectedReplay: 0, rejectedInvalid: 0 })
    // Neither replica had to reload the relay's state (no transform or hash disagreement).
    for (const page of [ann, bob.page]) expect(await page.evaluate(() => (window as unknown as Win).__collab.debug().client.resyncs)).toEqual([])

    // The relay holds only ciphertext: no cell value, name or label in any stored file.
    const room = await ann.evaluate(() => ((window as unknown as Win).__collab.state.doc.id as string).slice(2))
    await ann.evaluate(() => (window as unknown as Win).__collab.debug().client.receive({ t: 'compact' }))
    await expect.poll(() => JSON.parse(readFileSync(join(dataDir, 'rooms', room, 'snapshot.json'), 'utf8')).seq, { timeout: 15_000 }).toBeGreaterThan(0)
    const stored = relayFiles()
    expect(stored.length).toBeGreaterThan(1000)
    // (Short words as JSON strings: three letters alone turn up by chance in base64.)
    for (const plain of [marker, 'MARKER', 'Growth rate', 'Internet model', '"Bull"', '"Ann"', '"Bob"']) expect(stored, plain).not.toContain(plain)

    // No request either page made carried the room key or a token, and none had a fragment.
    for (const url of [...annUrls, ...bobUrls]) {
      expect(url).not.toContain('#')
      for (const secret of [...secretsOf(links.edit), ...secretsOf(links.view)]) expect(url).not.toContain(secret)
    }
    expect([...annUrls, ...bobUrls].filter((url) => url.includes('/api/collab/relay?')).length).toBeGreaterThanOrEqual(2)
  } finally {
    bob.problems.assertClean('Bob')
    await bob.context.close()
  }
})

test('internet collaboration: a view-only link cannot edit; a relay new to this computer is confirmed first', async ({ app: ann, browser }) => {
  test.setTimeout(150_000)
  await typeInCell(ann, 'A1', 'kept')
  const links = await shareOnInternet(ann, 'View test')
  // Forget the relay on this computer: opening the link must ask before connecting to it.
  await ann.evaluate(async (url) => {
    await fetch('/api/collab/relay/settings', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ remove: url }) })
  }, relayUrl)
  const { origin, path } = onOtherOrigin(links.view)
  const vic = await openUser(browser, origin, path)
  try {
    await signInAsGuest(vic.page, 'Vic')
    const join = vic.page.getByRole('dialog', { name: 'Open internet workbook' })
    await expect(join).toContainText('has not used before')
    await join.getByRole('button', { name: 'Connect and open' }).click()
    await expect(vic.page.getByTestId('collab-status')).toHaveText(/Connected/)
    await expectCell(vic.page, 'A1', 'kept')
    await expect(vic.page.locator('.cb-bar')).toContainText(/View only/)
    await typeInCell(vic.page, 'A1', 'changed by a viewer')
    await expectCell(vic.page, 'A1', 'kept')
    await ann.waitForTimeout(500)
    await expectCell(ann, 'A1', 'kept')
  } finally {
    vic.problems.assertClean('Vic')
    await vic.context.close()
  }
})

test('internet collaboration: Rotate link moves Bob to a new room and the old link stops working; Stop sharing ends it', async ({ app: ann, browser }) => {
  test.setTimeout(180_000)
  await typeInCell(ann, 'A1', 'v1')
  const links = await shareOnInternet(ann, 'Rotation')
  const { origin, path } = onOtherOrigin(links.edit)
  const bob = await openUser(browser, origin, path)
  try {
    await signInAsGuest(bob.page, 'Bob')
    await expect(bob.page.getByTestId('collab-status')).toHaveText(/Connected/)
    await expectCell(bob.page, 'A1', 'v1')
    const oldRoom = await bob.page.evaluate(() => (window as unknown as Win).__collab.state.doc.id as string)

    ann.on('dialog', (dialog) => void dialog.accept())
    await ann.getByRole('button', { name: 'Share…' }).click()
    const manage = ann.getByRole('dialog', { name: 'Share “Rotation”' })
    await manage.getByRole('button', { name: 'Rotate link' }).click()
    await expect.poll(() => manage.getByTestId('relay-edit-link').inputValue(), { timeout: 30_000 }).not.toBe(links.edit)
    const rotated = await manage.getByTestId('relay-edit-link').inputValue()
    await manage.getByRole('button', { name: 'Done' }).click()

    // Bob was moved: a new room, still connected, edits flow both ways.
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__collab.state.doc?.id ?? null), { timeout: 30_000 }).not.toBe(oldRoom)
    await expect(bob.page.getByTestId('collab-status')).toHaveText(/Connected/)
    await typeInCell(bob.page, 'B1', 'after rotation')
    await expectCell(ann, 'B1', 'after rotation')
    await settled(ann, bob.page)

    // The old link no longer opens anything.
    const late = await openUser(browser, origin, path)
    try {
      await signInAsGuest(late.page, 'Late')
      await expect(late.page.locator('.cb-notice')).toContainText(/no longer works/, { timeout: 20_000 })
      expect(await late.page.evaluate(() => (window as unknown as Win).__collab.state.doc)).toBeNull()
    } finally {
      late.problems.assertClean('old link')
      await late.context.close()
    }
    expect(rotated).not.toBe(links.edit)

    // Stop sharing: Bob is disconnected and keeps a local copy; the relay keeps nothing.
    const newRoom = await ann.evaluate(() => ((window as unknown as Win).__collab.state.doc.id as string).slice(2))
    expect(existsSync(join(dataDir, 'rooms', oldRoom.slice(2)))).toBe(false)
    await ann.getByRole('button', { name: 'Share…' }).click()
    await manage.getByRole('button', { name: 'Stop sharing' }).click()
    await expect(manage).toBeHidden()
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__collab.state.doc)).toBeNull()
    await expect(bob.page.locator('.cb-notice')).toContainText(/stopped sharing/)
    await expectCell(bob.page, 'B1', 'after rotation')
    expect(await ann.evaluate(() => (window as unknown as Win).__collab.state.doc)).toBeNull()
    expect(existsSync(join(dataDir, 'rooms', newRoom))).toBe(false)
  } finally {
    bob.problems.assertClean('Bob')
    await bob.context.close()
  }
})
