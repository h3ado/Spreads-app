/**
 * Cell history timings. Opt-in: HISTORY_BENCH=1 npx vitest run tests/history/bench.test.ts
 *
 * - one cell's history over a 100,000-line journal (cold: read + parse the file; warm: cached)
 * - appending to the journal (one change of 1 cell, as when a user types)
 */
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { HistoryJournal, type HistoryRecord } from '../../server/collab/history.mjs'

describe.runIf(process.env.HISTORY_BENCH)('cell history bench', () => {
  it('queries one cell over 100k journal lines in under 200 ms', () => {
    const dir = mkdtempSync(join(tmpdir(), 'history-bench-'))
    try {
      const path = join(dir, 'history.jsonl')
      const lines: string[] = []
      const now = Date.now()
      let rev = 0
      for (let i = 0; i < 100_000; i++) {
        if (i % 50 === 0) rev++
        const record: HistoryRecord = i % 1000 === 999
          ? { rev, time: now - (100_000 - i) * 1000, author: 'u1', sheetId: 's1', op: 'insert', axis: 'row', at: 5000, count: 1 }
          : { rev, time: now - (100_000 - i) * 1000, author: i % 2 ? 'u1' : 'u2', sheetId: 's1', row: (i * 7919) % 2000, col: i % 26, kind: 'value', before: { v: i - 1 }, after: { v: i } }
        lines.push(JSON.stringify(record))
      }
      writeFileSync(path, `${lines.join('\n')}\n`)
      const journal = new HistoryJournal(path, { maxAgeDays: 0 })
      let started = performance.now()
      const cold = journal.cellHistory({ sheetId: 's1', row: 13, col: 5 })
      const coldMs = performance.now() - started
      started = performance.now()
      const warm = journal.cellHistory({ sheetId: 's1', row: 13, col: 5 })
      const warmMs = performance.now() - started
      started = performance.now()
      for (let i = 0; i < 1000; i++) journal.append([{ rev: rev + 1 + i, time: now, author: 'u1', sheetId: 's1', row: 1, col: 1, kind: 'value', before: null, after: { v: i } }])
      const appendMs = (performance.now() - started) / 1000
      console.log(`[history bench] 100k-line journal: cold query ${coldMs.toFixed(1)} ms (${cold.changes.length} changes), warm ${warmMs.toFixed(2)} ms, append ${appendMs.toFixed(3)} ms per change`)
      expect(warm.changes.length).toBe(cold.changes.length)
      expect(coldMs).toBeLessThan(200)
      expect(warmMs).toBeLessThan(200)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
