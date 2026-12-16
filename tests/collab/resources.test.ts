/**
 * The replica's snapshots keep feature resources as they are now (src/collab/replica.ts). The
 * workbook model's own `save()` returns `resources` as they were when it was created, so a
 * server compaction or the reload after replaying the log used to drop every resource change
 * since: defined names, timelines, scenarios, the audit trail.
 */
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { UniverReplica } from '../../src/collab/replica'
import type { Mut } from '../../src/collab/ot/types'
import { blankWorkbook, createEngine, type Engine } from './sim'

const UNIT = 'shared-res'
let engine: Engine | null = null
let replica: UniverReplica | null = null
afterEach(() => {
  replica?.dispose()
  engine?.dispose()
  replica = null
  engine = null
})

function rig(refreshDelay: number): { engine: Engine; replica: UniverReplica } {
  engine = createEngine()
  const e = engine
  replica = new UniverReplica(e.injector, UNIT, {
    load: (data, id) => {
      if (e.univerAPI.getWorkbook(id)) e.univerAPI.disposeUnit(id)
      e.univerAPI.createWorkbook(data)
    },
    refreshDelay,
  }, { onLocal: () => {} })
  return { engine: e, replica }
}

const defineName: Mut = { id: 'formula.mutation.set-defined-name', params: { unitId: UNIT, id: 'n1', name: 'Rate', formulaOrRefString: 'Sheet1!$A$1' } } as Mut
const names = (e: Engine) => Object.values(e.injector.get(IDefinedNamesService).getDefinedNameMap(UNIT) ?? {}).map((n) => n.name)
const savedNames = (snapshot: Record<string, unknown>) => {
  const res = ((snapshot.resources ?? []) as Array<{ name: string; data: string }>).find((r) => r.name === 'SHEET_DEFINED_NAME_PLUGIN')
  return res?.data ? Object.values(JSON.parse(res.data) as Record<string, { name: string }>).map((n) => n.name) : []
}

describe('replica snapshots keep resources', () => {
  it('a snapshot for compaction holds a defined name added after the workbook loaded', () => {
    const { engine: e, replica: r } = rig(0)
    r.load({ ...blankWorkbook(), id: UNIT } as Record<string, unknown>, [])
    r.apply([defineName])
    expect(names(e)).toEqual(['Rate'])
    expect(savedNames(r.snapshot())).toEqual(['Rate'])
  })

  it('the reload after replaying the log keeps what the log added', async () => {
    const { engine: e, replica: r } = rig(5)
    r.load({ ...blankWorkbook(), id: UNIT } as Record<string, unknown>, [{ rev: 1, muts: [defineName] } as never])
    expect(names(e)).toEqual(['Rate'])
    await new Promise((resolve) => setTimeout(resolve, 50))
    expect(names(e)).toEqual(['Rate'])
  })
})
