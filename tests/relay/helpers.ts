/** A relay on 127.0.0.1 (any free port, temporary data folder) and a small WebSocket client for tests. */
import { mkdtempSync, readdirSync, readFileSync, rmSync, statSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import WebSocket from 'ws'
import { relayConfig } from '../../server/relay/config.mjs'
import { createRelay } from '../../server/relay/relay.mjs'

type Message = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

export interface Rig {
  url: string
  dir: string
  logs: string[]
  relay: ReturnType<typeof createRelay>
  clock: { now: number }
  close(): Promise<void>
}

export async function startRelay(env: Record<string, string> = {}, options: Parameters<typeof createRelay>[1] = {}): Promise<Rig> {
  const dir = mkdtempSync(join(tmpdir(), 'relay-test-'))
  const config = relayConfig({ RELAY_PORT: '0', RELAY_DATA_DIR: dir, RELAY_OPEN_ROOMS: '1', ...env })
  const logs: string[] = []
  const clock = { now: Date.now() }
  const relay = createRelay(config, { log: (line) => logs.push(line), now: () => clock.now, ...options })
  const address = await relay.listen()
  return {
    url: `ws://127.0.0.1:${address.port}`,
    dir,
    logs,
    relay,
    clock,
    close: async () => {
      await relay.close()
      rmSync(dir, { recursive: true, force: true })
    },
  }
}

export interface TestClient {
  ws: WebSocket
  inbox: Message[]
  send(message: Message): void
  /** The next message matching `accept` (waits up to 5 s). */
  next(accept?: (message: Message) => boolean): Promise<Message>
  closed: Promise<{ code: number }>
  close(): void
}

export async function connect(url: string, headers: Record<string, string> = {}): Promise<TestClient> {
  const ws = new WebSocket(url, { headers })
  const inbox: Message[] = []
  const waiters: Array<() => void> = []
  ws.on('message', (data) => {
    inbox.push(JSON.parse(data.toString()))
    waiters.splice(0).forEach((w) => w())
  })
  const closed = new Promise<{ code: number }>((resolve) => ws.on('close', (code) => {
    resolve({ code })
    waiters.splice(0).forEach((w) => w())
  }))
  await new Promise<void>((resolve, reject) => {
    ws.once('open', () => resolve())
    ws.once('error', reject)
  })
  return {
    ws,
    inbox,
    send: (message) => ws.send(JSON.stringify(message)),
    async next(accept = () => true) {
      const deadline = Date.now() + 5000
      for (;;) {
        const index = inbox.findIndex(accept)
        if (index >= 0) return inbox.splice(index, 1)[0]
        if (ws.readyState === WebSocket.CLOSED) throw new Error(`closed while waiting; inbox: ${JSON.stringify(inbox).slice(0, 300)}`)
        if (Date.now() > deadline) throw new Error(`timed out; inbox: ${JSON.stringify(inbox).slice(0, 300)}`)
        await new Promise<void>((resolve) => {
          waiters.push(resolve)
          setTimeout(resolve, 100)
        })
      }
    },
    closed,
    close: () => ws.close(),
  }
}

export const ofType = (t: string) => (m: Message) => m.t === t

/** Every file under a folder, as text (to grep the relay's storage). */
export function allFiles(dir: string): string {
  let out = ''
  for (const name of readdirSync(dir)) {
    const path = join(dir, name)
    out += statSync(path).isDirectory() ? allFiles(path) : `${readFileSync(path, 'utf8')}\n`
  }
  return out
}

/** Creates a room (open rooms) and uploads a (fake, opaque) first snapshot; returns the tokens and an owner client. */
export async function makeRoom(rig: Rig, snapshotCt = 'c25hcHNob3Q') {
  const owner = await connect(rig.url)
  owner.send({ t: 'create' })
  const created = await owner.next(ofType('created'))
  owner.send({ t: 'snapshot', seq: 0, ct: snapshotCt })
  await owner.next(ofType('snapshot-ok'))
  return { owner, room: created.room as string, tokens: created.tokens as { owner: string; write: string; read: string } }
}
