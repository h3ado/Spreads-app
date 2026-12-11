import { describe, expect, it } from 'vitest'
import { connectionsOf, dependentsOfConnections, findCycles, refreshOrder } from '../../src/query/deps'
import { type Query, readResource } from '../../src/query/model'

const q = (id: string, source: Query['source'], refs: { merge?: string; append?: string[] } = {}, extra: Partial<Query> = {}): Query => ({
  id, name: id.toUpperCase(), source, destination: { kind: 'none' },
  steps: [
    ...(refs.merge ? [{ id: `${id}-m`, type: 'merge' as const, queryId: refs.merge, join: 'left' as const, keys: [{ left: 'a', right: 'a' }], expand: [] }] : []),
    ...(refs.append ? [{ id: `${id}-a`, type: 'append' as const, queryIds: refs.append }] : []),
  ],
  ...extra,
})

describe('query dependencies', () => {
  // conn1 -> a -> b -> d ; c (merge a) -> d (append c); e reads conn2
  const queries = [
    q('d', { kind: 'query', queryId: 'b' }, { append: ['c'] }),
    q('b', { kind: 'query', queryId: 'a' }),
    q('a', { kind: 'connection', connectionId: 'conn1' }),
    q('c', { kind: 'data-table', tableId: 't' }, { merge: 'a' }),
    q('e', { kind: 'connection', connectionId: 'conn2' }),
  ]

  it('orders a refresh so every query runs after the ones it uses', () => {
    expect(refreshOrder(queries, ['a']).order).toEqual(['a', 'b', 'c', 'd'])
    expect(refreshOrder(queries, ['c']).order).toEqual(['c', 'd'])
    expect(refreshOrder(queries, queries.map((x) => x.id)).order).toEqual(['a', 'b', 'c', 'd', 'e'])
  })

  it('finds the queries to re-run after a connection refresh', () => {
    expect(dependentsOfConnections(queries, ['conn1'])).toEqual(['a', 'b', 'c', 'd'])
    expect(dependentsOfConnections(queries, ['conn2'])).toEqual(['e'])
    const optedOut = queries.map((x) => (x.id === 'a' ? { ...x, loadOptions: { refreshWithSource: false } } : x))
    expect(dependentsOfConnections(optedOut, ['conn1'])).toEqual([])
  })

  it('knows which connections a query reads through references', () => {
    expect(connectionsOf(queries, queries[0])).toEqual(['conn1'])
    expect(connectionsOf(queries, queries[3])).toEqual(['conn1'])
  })

  it('detects circles and leaves them out of the order', () => {
    const looped = [
      q('x', { kind: 'query', queryId: 'y' }),
      q('y', { kind: 'data-table', tableId: 't' }, { merge: 'z' }),
      q('z', { kind: 'query', queryId: 'x' }),
      q('w', { kind: 'query', queryId: 'x' }),
      q('self', { kind: 'data-table', tableId: 't' }, { append: ['self'] }),
      q('ok', { kind: 'data-table', tableId: 't' }),
    ]
    const cycles = findCycles(looped)
    expect(cycles).toContainEqual(['x', 'y', 'z', 'x'])
    expect(cycles).toContainEqual(['self', 'self'])
    const { order, cyclic } = refreshOrder(looped, looped.map((x) => x.id))
    expect(order).toEqual(['ok'])
    expect(cyclic.sort()).toEqual(['self', 'w', 'x', 'y', 'z'])
  })
})

describe('stored queries', () => {
  it('reads stored JSON, dropping damaged steps and queries', () => {
    const resource = readResource({
      version: 1,
      queries: [
        {
          id: 'q1', name: 'Sales', source: { kind: 'range', sheetId: 's1', area: { row: 0, column: 0, rows: 5, columns: 3 } },
          steps: [
            { id: 'a', type: 'filter', group: { join: 'or', items: [{ column: 'x', op: 'equals', value: 1 }, { column: 'y', op: 'bogus' }, { join: 'and', items: [] }] } },
            { id: 'b', type: 'nope' },
            { id: 'a', type: 'sort', keys: [] },
            { id: 'c', type: 'keepRows', mode: 'bottom', count: -4 },
            { id: 'd', type: 'changeType', changes: [{ column: 'x', to: 'date' }, { column: 'y', to: 'blob' }], locale: { decimal: ',', dateOrder: 'dmy' } },
          ],
          destination: { kind: 'sheet', sheetId: 's2', row: 1, column: 2, table: true },
          rowCount: 12,
        },
        { id: 'q2', source: { kind: 'magic' } },
        { id: 'q3', name: 'Ref', source: { kind: 'query', queryId: 'q1' }, destination: { kind: 'duckdb', table: 'clean' } },
        'garbage',
      ],
    })
    expect(resource.queries.map((x) => x.id)).toEqual(['q1', 'q3'])
    const [first, second] = resource.queries
    expect(first.steps.map((s) => s.id)).toEqual(['a', 'c', 'd'])
    expect(first.steps[0]).toEqual({ id: 'a', type: 'filter', group: { join: 'or', items: [{ column: 'x', op: 'equals', value: 1 }, { join: 'and', items: [] }] } })
    expect(first.steps[1]).toMatchObject({ mode: 'bottom', count: 0 })
    expect(first.steps[2]).toEqual({ id: 'd', type: 'changeType', changes: [{ column: 'x', to: 'date' }], locale: { decimal: ',', dateOrder: 'dmy' } })
    expect(first.destination).toEqual({ kind: 'sheet', sheetId: 's2', row: 1, column: 2, table: true })
    expect(second.destination).toEqual({ kind: 'duckdb', table: 'clean' })
    expect(readResource(null)).toEqual({ version: 1, queries: [] })
  })
})
