import { ident, sql } from '../../src/data/db/sql'
import type { Column } from '../../src/data/model'
import type { SourceTable } from '../../src/data/model/joins'
import { DaxCompiler, type DaxModel } from '../../src/data/model/dax/compile'
import { DATE_TABLE_COLUMNS, dateTableSelect } from '../../src/data/model/dax/date-table'
import type { Measure, Relationship } from '../../src/data/model/types'
import type { TestDb } from './helpers'

/**
 * A star schema for the DAX tests: Sales → Region, Sales → Product, Sales → Date
 * (a date table built by `dateTableSelect` from Sales[OrderDate]: every day of 2023
 * and 2024). Sales has one row per region (East, West) on the 10th of every month
 * of both years, plus one on 29 Feb 2024; North has no sales. Expected numbers are
 * computed from `SALES_ROWS` in plain JavaScript.
 */
export interface SaleRow {
  id: number
  date: string
  year: number
  month: number
  regionId: number
  productId: number
  units: number
  amount: number
}

export const REGIONS = [{ id: 1, name: 'East' }, { id: 2, name: 'West' }, { id: 3, name: 'North' }]
export const PRODUCTS = [{ id: 10, name: 'Apple', category: 'Fruit', price: 1.5 }, { id: 11, name: 'Pear', category: 'Fruit', price: 2 }, { id: 12, name: 'Carrot', category: 'Veg', price: 0.5 }]

export const SALES_ROWS: SaleRow[] = (() => {
  const rows: SaleRow[] = []
  let id = 1
  for (const year of [2023, 2024]) {
    for (let month = 1; month <= 12; month++) {
      for (const regionId of [1, 2]) {
        const units = regionId * month
        rows.push({
          id: id++,
          date: `${year}-${String(month).padStart(2, '0')}-10`,
          year,
          month,
          regionId,
          productId: 10 + ((month + regionId) % 3),
          units,
          amount: (year === 2023 ? 100 : 150) + month + (regionId === 2 ? 1000 : 0),
        })
      }
    }
  }
  rows.push({ id: id++, date: '2024-02-29', year: 2024, month: 2, regionId: 1, productId: 12, units: 1, amount: 7 })
  return rows
})()

const col = (name: string, type: string, kind: Column['kind']): Column => ({ name, type, kind })

export const DAX_TABLES: SourceTable[] = [
  { id: 'sales', name: 'Sales', relation: ident('dx_sales'), columns: [col('OrderId', 'INTEGER', 'number'), col('OrderDate', 'DATE', 'date'), col('RegionId', 'INTEGER', 'number'), col('ProductId', 'INTEGER', 'number'), col('Units', 'INTEGER', 'number'), col('Amount', 'DOUBLE', 'number')] },
  { id: 'region', name: 'Region', relation: ident('dx_region'), columns: [col('RegionId', 'INTEGER', 'number'), col('Name', 'VARCHAR', 'text')] },
  { id: 'product', name: 'Product', relation: ident('dx_product'), columns: [col('ProductId', 'INTEGER', 'number'), col('Product', 'VARCHAR', 'text'), col('Category', 'VARCHAR', 'text'), col('Price', 'DOUBLE', 'number')] },
  { id: 'date', name: 'Date', relation: ident('dx_date'), columns: DATE_TABLE_COLUMNS },
]

const rel = (id: string, fromTable: string, fromColumn: string, toTable: string, toColumn: string): Relationship => ({
  id, fromTable, fromColumn, toTable, toColumn, cardinality: 'many-to-one', active: true, crossFilter: 'single',
})

export const DAX_RELATIONSHIPS: Relationship[] = [
  rel('r1', 'sales', 'RegionId', 'region', 'RegionId'),
  rel('r2', 'sales', 'ProductId', 'product', 'ProductId'),
  rel('r3', 'sales', 'OrderDate', 'date', 'Date'),
]

export function loadDaxFixture(db: TestDb): void {
  db.script(`
    CREATE TABLE dx_region ("RegionId" INTEGER, "Name" VARCHAR);
    CREATE TABLE dx_product ("ProductId" INTEGER, "Product" VARCHAR, "Category" VARCHAR, "Price" DOUBLE);
    CREATE TABLE dx_sales ("OrderId" INTEGER, "OrderDate" DATE, "RegionId" INTEGER, "ProductId" INTEGER, "Units" INTEGER, "Amount" DOUBLE)
  `)
  db.script(`INSERT INTO dx_region VALUES ${REGIONS.map((r) => `(${r.id}, '${r.name}')`).join(', ')}`)
  db.script(`INSERT INTO dx_product VALUES ${PRODUCTS.map((p) => `(${p.id}, '${p.name}', '${p.category}', ${p.price})`).join(', ')}`)
  db.script(`INSERT INTO dx_sales VALUES ${SALES_ROWS.map((s) => `(${s.id}, DATE '${s.date}', ${s.regionId}, ${s.productId}, ${s.units}, ${s.amount})`).join(', ')}`)
  const select = dateTableSelect(ident('dx_sales'), 'OrderDate')
  db.run(sql`CREATE TABLE dx_date AS ${select}`)
}

let seq = 0
export function measure(name: string, expression: string, tableId = 'sales'): Measure {
  return { id: `m${++seq}_${name}`, tableId, name, expression, language: 'dax' }
}

export function daxModel(measures: Measure[], dateTables: Record<string, string> = { date: 'Date' }): DaxModel {
  return { tables: DAX_TABLES, relationships: DAX_RELATIONSHIPS, measures, dateTables: new Map(Object.entries(dateTables)) }
}

/** Evaluates one measure over the whole model (no filters) or in a context. */
export function evaluate(db: TestDb, measures: Measure[], name: string, preds: Parameters<DaxCompiler['measureSql']>[1] = [], dateTables?: Record<string, string>): number | null {
  const model = daxModel(measures, dateTables)
  const target = measures.find((m) => m.name === name)!
  const expr = new DaxCompiler(model).measureSql(target, preds)
  const value = db.run(sql`SELECT ${expr} AS v`).rows[0][0]
  return value === null ? null : Math.round(Number(value) * 1e9) / 1e9
}

export const sum = (rows: SaleRow[], f: (row: SaleRow) => number = (row) => row.amount) => rows.reduce((total, row) => total + f(row), 0)
