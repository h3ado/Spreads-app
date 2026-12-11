import { describe, expect, it } from 'vitest'
import {
  checkRelationship, pathsBetween, pickSuggestions, reachable, suggestionCandidates, typesMatch, uniquenessWarning,
} from '../../../src/data/model/relationships'
import { qualifiedName, splitQualified } from '../../../src/data/model/types'
import { RELATIONSHIPS, SECOND_ROUTE, TABLES } from './star'

const base = { cardinality: 'many-to-one' as const, active: true, crossFilter: 'single' as const }

describe('relationship validation', () => {
  it('accepts matching key types', () => {
    const check = checkRelationship({ ...base, fromTable: 'sales', fromColumn: 'ProductId', toTable: 'products', toColumn: 'ProductId' }, TABLES, [])
    expect(check).toEqual({ errors: [], warnings: [], inactive: false })
  })

  it('refuses keys of different kinds', () => {
    const check = checkRelationship({ ...base, fromTable: 'sales', fromColumn: 'CustomerId', toTable: 'products', toColumn: 'ProductId' }, TABLES, [])
    expect(check.errors.join(' ')).toMatch(/Sales\[CustomerId\] is VARCHAR but Products\[ProductId\] is INTEGER/)
  })

  it('treats integer and decimal columns as the same kind', () => {
    expect(typesMatch({ name: 'a', type: 'INTEGER', kind: 'number' }, { name: 'b', type: 'DOUBLE', kind: 'number' })).toBe(true)
    expect(typesMatch({ name: 'a', type: 'DATE', kind: 'date' }, { name: 'b', type: 'TIMESTAMP', kind: 'datetime' })).toBe(true)
    expect(typesMatch({ name: 'a', type: 'BLOB', kind: 'other' }, { name: 'b', type: 'VARCHAR', kind: 'text' })).toBe(false)
  })

  it('refuses missing tables and columns, self relations and duplicates', () => {
    expect(checkRelationship({ ...base, fromTable: 'nope', fromColumn: 'x', toTable: 'products', toColumn: 'ProductId' }, TABLES, []).errors).toHaveLength(1)
    expect(checkRelationship({ ...base, fromTable: 'sales', fromColumn: 'Gone', toTable: 'products', toColumn: 'ProductId' }, TABLES, []).errors[0]).toMatch(/no column "Gone"/)
    expect(checkRelationship({ ...base, fromTable: 'sales', fromColumn: 'SaleId', toTable: 'sales', toColumn: 'SaleId' }, TABLES, []).errors[0]).toMatch(/itself/)
    expect(checkRelationship({ ...base, fromTable: 'sales', fromColumn: 'ProductId', toTable: 'products', toColumn: 'ProductId' }, TABLES, RELATIONSHIPS).errors[0]).toMatch(/already related/)
  })

  it('refuses a circle and makes a second active route inactive', () => {
    const reverse = checkRelationship({ ...base, fromTable: 'products', fromColumn: 'ProductId', toTable: 'sales', toColumn: 'ProductId' }, TABLES, RELATIONSHIPS)
    expect(reverse.errors.join(' ')).toMatch(/circle/)
    const second = checkRelationship(SECOND_ROUTE, TABLES, RELATIONSHIPS)
    expect(second.errors).toEqual([])
    // Customers -> Products is a new pair, but Sales then reaches Products (and Categories) twice: a warning.
    expect(second.inactive).toBe(false)
    expect(second.warnings.join(' ')).toMatch(/Sales reaches Products in more than one way/)
    expect(second.warnings.join(' ')).toMatch(/Sales reaches Categories in more than one way/)
    const parallel = checkRelationship({ ...base, fromTable: 'sales', fromColumn: 'Qty', toTable: 'products', toColumn: 'CategoryId' }, TABLES, RELATIONSHIPS)
    expect(parallel.inactive).toBe(true)
    expect(parallel.warnings[0]).toMatch(/created inactive/)
  })

  it('warns when the "one" side has repeated values', () => {
    expect(uniquenessWarning('Products', 'CategoryId', 0)).toBeNull()
    expect(uniquenessWarning('Products', 'CategoryId', 1)).toMatch(/Products\[CategoryId\] is not unique \(1 repeated value\)/)
    expect(uniquenessWarning('Products', 'CategoryId', 1200)).toMatch(/1,200 repeated values/)
  })
})

describe('paths through the model', () => {
  it('finds one- and two-hop paths along active relationships', () => {
    expect(pathsBetween('sales', 'products', RELATIONSHIPS).map((path) => path.map((step) => step.id))).toEqual([['r1']])
    expect(pathsBetween('sales', 'categories', RELATIONSHIPS).map((path) => path.map((step) => step.id))).toEqual([['r1', 'r2']])
    // Filters flow from the one side to the many side only.
    expect(pathsBetween('products', 'sales', RELATIONSHIPS)).toEqual([])
    expect(pathsBetween('sales', 'products', RELATIONSHIPS.map((rel) => ({ ...rel, active: false })))).toEqual([])
  })

  it('reports tables reached in more than one way', () => {
    const reach = reachable('sales', TABLES, [...RELATIONSHIPS, SECOND_ROUTE])
    expect(reach.get('customers')?.ambiguous).toBeNull()
    expect(reach.get('products')?.path).toBeNull()
    expect(reach.get('products')?.ambiguous).toMatch(/Products can be reached from Sales in 2 ways/)
    expect(reach.get('categories')?.ambiguous).toMatch(/2 ways/)
    // Inactive, the second route no longer counts.
    expect(reachable('sales', TABLES, [...RELATIONSHIPS, { ...SECOND_ROUTE, active: false }]).get('products')?.ambiguous).toBeNull()
  })
})

describe('suggestions', () => {
  it('pairs same-name columns whose lookup side is unique', () => {
    const tables = TABLES
    const candidates = suggestionCandidates(tables, [])
    const unique = new Set(['products|ProductId', 'categories|CategoryId', 'customers|CustomerId', 'sales|SaleId'])
    const rows: Record<string, number> = { sales: 6, products: 3, categories: 2, customers: 3 }
    const picked = pickSuggestions(candidates, (table, column) => unique.has(`${table}|${column}`), (table) => rows[table])
    expect(picked.map((s) => `${s.fromTable}.${s.fromColumn}->${s.toTable}.${s.toColumn}`).sort()).toEqual([
      'products.CategoryId->categories.CategoryId',
      'sales.CustomerId->customers.CustomerId',
      'sales.ProductId->products.ProductId',
    ])
    // Already related pairs are not suggested again.
    expect(suggestionCandidates(tables, RELATIONSHIPS).some((s) => s.fromTable === 'sales' && s.toTable === 'products')).toBe(false)
  })
})

describe('qualified field names', () => {
  it('round-trip, with ] doubled', () => {
    expect(qualifiedName('Products', 'Category')).toBe('Products[Category]')
    expect(splitQualified('Products[Category]')).toEqual({ table: 'Products', column: 'Category' })
    expect(splitQualified(qualifiedName('T', 'a]b'))).toEqual({ table: 'T', column: 'a]b' })
    expect(splitQualified('plain')).toBeNull()
    expect(splitQualified('[x]')).toBeNull()
    expect(splitQualified('T[a]b]')).toBeNull()
  })
})
