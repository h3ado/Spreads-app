import { describe, expect, it } from 'vitest'
import { findOrphanedRecovery, type RecoveryRecord } from '../../src/workbook/versions/feature'

const record = (docKey: string, savedAt: number): RecoveryRecord => ({ docKey, name: docKey, savedAt, size: 1, data: '{}' })
const locks = (held: string[]) => ({
  request: async () => undefined,
  query: async () => ({ held: held.map((name) => ({ name })) }),
})

describe('crash recovery across windows', () => {
  const own = 'session:me'

  it('offers nothing while the other window that wrote the copy is still open', async () => {
    const records = [record('session:other', 10)]
    expect(await findOrphanedRecovery(records, own, locks(['spreads-recovery:other']))).toBeNull()
  })

  it('offers the newest copy of a window that closed or crashed', async () => {
    const records = [record('session:gone-old', 10), record('session:gone-new', 20), record('session:open', 30)]
    const found = await findOrphanedRecovery(records, own, locks(['spreads-recovery:open', 'spreads-recovery:me']))
    expect(found?.docKey).toBe('session:gone-new')
  })

  it('never offers this window its own copy', async () => {
    expect(await findOrphanedRecovery([record(own, 10)], own, locks([]))).toBeNull()
  })

  it('still offers the copy written before recovery was kept per window', async () => {
    expect((await findOrphanedRecovery([record('current', 10)], own, locks([])))?.docKey).toBe('current')
  })

  it('ignores unrelated locks and records, and falls back to every other copy without Web Locks', async () => {
    const records = [record('session:other', 10), record('something-else', 50)]
    expect((await findOrphanedRecovery(records, own, locks(['other-lock'])))?.docKey).toBe('session:other')
    expect((await findOrphanedRecovery(records, own, null))?.docKey).toBe('session:other')
  })
})
