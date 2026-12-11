import { describe, expect, it } from 'vitest'
import { keyedInfo, sameKeyConflict } from '../../src/collab/ot/keyed'
import { SET_QUERY_MUTATION } from '../../src/query/store'

describe('queries in live collaboration', () => {
  it('syncs each query as keyed state: last writer wins per query', () => {
    const edit = (id: string, name: string) => ({ id: SET_QUERY_MUTATION, params: { unitId: 'u', id, query: { id, name } } })
    const a = edit('q1', 'mine')
    const b = edit('q1', 'theirs')
    const c = edit('q2', 'other')
    expect(keyedInfo(a)).toEqual({ key: `${SET_QUERY_MUTATION}::q1` })
    expect(sameKeyConflict(a, b, keyedInfo(a)!, keyedInfo(b)!)).toEqual([[a], []])
    expect(sameKeyConflict(a, c, keyedInfo(a)!, keyedInfo(c)!)).toEqual([[a], [c]])
  })
})
