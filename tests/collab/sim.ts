/**
 * An in-process collaboration rig: the real server hub (server/collab/hub.mjs) on
 * a temporary data directory, and N clients, each a real headless Univer
 * (sheets + formula engine) bound through the real replica and client code.
 * Messages wait in queues until the test delivers them, so any interleaving of
 * edits, deliveries, disconnects and reconnects can be produced.
 */
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Injector, IWorkbookData } from '@univerjs/presets'
import { createUniver, ICommandService, IUniverInstanceService, LocaleType, mergeLocales } from '@univerjs/presets'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import sheetsEnUS from '@univerjs/sheets/locale/en-US'
import { UserStore } from '../../server/collab/auth.mjs'
import { CollabHub, unitIdFor } from '../../server/collab/hub.mjs'
import { DocStore } from '../../server/collab/store.mjs'
import { CollabClient, type LogEntry } from '../../src/collab/client'
import { canonical, comparableWorkbook } from '../../src/collab/hash'
import type { Mut } from '../../src/collab/ot/types'
import { UniverReplica } from '../../src/collab/replica'

import '@univerjs/sheets/facade'

type Message = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

export function blankWorkbook(): Partial<IWorkbookData> {
  return {
    name: 'Shared',
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 40, columnCount: 12 } },
  }
}

export interface Engine {
  univerAPI: ReturnType<typeof createUniver>['univerAPI']
  injector: Injector
  dispose(): void
}

export function createEngine(): Engine {
  const { univerAPI } = createUniver({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: mergeLocales(sheetsEnUS) },
    presets: [],
    plugins: [UniverSheetsPlugin, UniverFormulaEnginePlugin, UniverSheetsFormulaPlugin],
  })
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  return { univerAPI, injector, dispose: () => univerAPI.dispose() }
}

export class SimClient {
  readonly inbox: Message[] = []
  readonly outbox: Message[] = []
  online = false
  replica: UniverReplica
  client: CollabClient
  notices: string[] = []
  /** What this replica did, in order (COLLAB_TRACE=1). */
  readonly trace: string[] = []
  private session: { message(m: unknown): void; close(): void } | null = null

  constructor(readonly sim: Sim, readonly index: number, readonly engine: Engine, readonly user: { id: string }) {
    const unitId = unitIdFor(sim.docId)
    this.replica = new UniverReplica(engine.injector, unitId, {
      load: (data, id) => {
        const api = engine.univerAPI
        if (api.getWorkbook(id)) api.disposeUnit(id)
        api.createWorkbook(data)
        engine.injector.get(IUniverInstanceService).focusUnit(id)
      },
      refreshDelay: 0,
    }, {
      onLocal: (muts) => {
        if (TRACE) this.trace.push(`local ${short(muts)}`)
        this.client.local(muts)
      },
      notice: (text) => this.notices.push(text),
    })
    this.client = new CollabClient(sim.docId, `client-${index}-${sim.runId}`, this.replica, {
      notice: (text) => this.notices.push(text),
    })
    if (TRACE) {
      const apply = this.replica.apply.bind(this.replica)
      this.replica.apply = (muts) => {
        this.trace.push(`apply ${short(muts)}`)
        apply(muts)
      }
    }
  }

  get unitId(): string {
    return this.replica.unitId
  }

  commands(): ICommandService {
    return this.engine.injector.get(ICommandService)
  }

  /** Opens a connection to the hub (the client says hello at once). */
  connect(): void {
    this.online = true
    this.session = this.sim.hub.connect({
      send: (message: unknown) => {
        if (this.online) this.inbox.push(JSON.parse(JSON.stringify(message)))
      },
      close: () => this.disconnect(),
    }, this.sim.users.get(this.user.id)!)
    this.client.connected((message) => {
      if (this.online) this.outbox.push(JSON.parse(JSON.stringify(message)))
    })
  }

  /** Drops the connection: queued messages in both directions are lost, as on a real socket. */
  disconnect(): void {
    if (!this.online) return
    this.online = false
    this.inbox.length = 0
    this.outbox.length = 0
    this.session?.close()
    this.session = null
    this.client.disconnected()
  }

  deliverToServer(): boolean {
    const message = this.outbox.shift()
    if (!message || !this.session) return false
    this.session.message(message)
    return true
  }

  deliverToClient(): boolean {
    const message = this.inbox.shift()
    if (!message) return false
    this.client.receive(message)
    return true
  }

  /** Runs a command on this replica as a local edit and hands its mutations to the client. */
  async run(id: string, params: object): Promise<boolean> {
    let ok = false
    try {
      ok = await this.commands().executeCommand(id, params)
    } catch {
      ok = false
    }
    this.replica.flushBatch()
    return ok
  }

  comparable(): string {
    const workbook = this.replica.workbook()
    return workbook ? canonical(comparableWorkbook(workbook.save() as unknown as Record<string, unknown>)) : ''
  }

  dispose(): void {
    this.disconnect()
    this.replica.dispose()
    const api = this.engine.univerAPI
    if (api.getWorkbook(this.unitId)) api.disposeUnit(this.unitId)
  }
}

let runCounter = 0
const TRACE = process.env.COLLAB_TRACE === '1'

/** A compact description of mutations for traces. */
export function short(muts: Mut[]): string {
  return muts.map((m) => {
    const p = m.params
    const tail = m.id.replace(/^.*mutation\./, '')
    if (p.range) return `${tail}[${p.range.startRow}-${p.range.endRow},${p.range.startColumn}-${p.range.endColumn}]`
    if (p.ranges) return `${tail}${JSON.stringify(p.ranges.map((r: Record<string, number>) => [r.startRow, r.endRow, r.startColumn, r.endColumn]))}`
    if (p.cellValue) return `${tail}${JSON.stringify(p.cellValue)}`
    if (p.sourceRange) return `${tail}[${p.sourceRange.startRow}->${p.targetRange.startRow}]`
    return `${tail}${JSON.stringify(p).slice(0, 120)}`
  }).join(' ; ')
}

export class Sim {
  readonly dir = mkdtempSync(join(tmpdir(), 'collab-sim-'))
  readonly store = new DocStore(this.dir)
  readonly users = new UserStore(this.dir)
  readonly hub: CollabHub
  readonly docId: string
  readonly runId = (runCounter++).toString(36)
  readonly clients: SimClient[] = []

  constructor(engines: Engine[], options: { workbook?: Partial<IWorkbookData>; compactEvery?: number; roles?: Array<'edit' | 'view'> } = {}) {
    this.hub = new CollabHub({ store: this.store, users: this.users, compactEvery: options.compactEvery ?? 1_000_000 })
    const owner = this.users.guest({ name: 'Owner' })
    const meta = this.store.create({ name: 'Shared', ownerId: owner.id, workbook: { ...(options.workbook ?? blankWorkbook()), id: 'ignored' } as Record<string, unknown> })
    this.docId = meta.id
    engines.forEach((engine, index) => {
      let user = owner
      if (index > 0) {
        user = this.users.guest({ name: `User ${index}` })
        const role = options.roles?.[index] ?? 'edit'
        const { link } = this.store.addLink(meta, { role, createdBy: owner.id })
        meta.grants.push({ userId: user.id, linkId: link.id, at: new Date().toISOString() })
        this.store.saveMeta(meta)
      }
      this.clients.push(new SimClient(this, index, engine, user))
    })
  }

  /** Delivers every queued message until nothing moves. */
  settle(): void {
    for (let guard = 0; guard < 100_000; guard++) {
      let moved = false
      for (const client of this.clients) {
        while (client.deliverToServer()) moved = true
        while (client.deliverToClient()) moved = true
      }
      if (!moved) return
    }
    throw new Error('Messages kept flowing: the clients did not settle.')
  }

  /** The document as the server has it, loaded into a fresh replica (snapshot + log). */
  reference(engine: Engine): string {
    const snapshot = this.store.snapshot(this.docId)
    const log = this.store.log(this.docId).filter((entry: LogEntry) => entry.rev > snapshot.rev)
    const unitId = `reference-${this.runId}`
    const replica = new UniverReplica(engine.injector, unitIdFor(this.docId), {
      load: (data) => {
        const api = engine.univerAPI
        if (api.getWorkbook(unitIdFor(this.docId))) api.disposeUnit(unitIdFor(this.docId))
        api.createWorkbook(data)
      },
      refreshDelay: 0,
    }, { onLocal: () => {} })
    replica.load(snapshot.workbook, log)
    const workbook = replica.workbook()
    const text = workbook ? canonical(comparableWorkbook(workbook.save() as unknown as Record<string, unknown>)) : ''
    replica.dispose()
    engine.univerAPI.disposeUnit(unitIdFor(this.docId))
    void unitId
    return text
  }

  dispose(): void {
    for (const client of this.clients) client.dispose()
    rmSync(this.dir, { recursive: true, force: true })
  }
}

export function mulberry32(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) >>> 0
    let t = a
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

export type { Mut }
