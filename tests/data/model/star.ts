import { ident } from '../../../src/data/db/sql'
import type { Column } from '../../../src/data/model'
import type { SourceTable } from '../../../src/data/model/joins'
import type { Relationship } from '../../../src/data/model/types'

/**
 * A small star schema whose numbers are easy to check by hand:
 * Sales -> Products -> Categories, Sales -> Customers. Sale 6 refers to a product
 * that does not exist (its category and price are blank).
 *
 * Revenue by category: Fruit 140, Veg 8, (blank) 5; total 153.
 * Revenue by region: East 55, West 98.
 */
export const STAR_FIXTURE = `
  CREATE TABLE categories ("CategoryId" INTEGER, "Category" VARCHAR);
  INSERT INTO categories VALUES (1, 'Fruit'), (2, 'Veg');
  CREATE TABLE products ("ProductId" INTEGER, "Product" VARCHAR, "CategoryId" INTEGER, "Price" DOUBLE);
  INSERT INTO products VALUES (10, 'Apple', 1, 1.0), (11, 'Pear', 1, 2.0), (12, 'Carrot', 2, 0.5);
  CREATE TABLE customers ("CustomerId" VARCHAR, "Region" VARCHAR, "FavouriteProduct" INTEGER);
  INSERT INTO customers VALUES ('C1', 'East', 10), ('C2', 'West', 12), ('C3', 'West', 11);
  CREATE TABLE sales ("SaleId" INTEGER, "ProductId" INTEGER, "CustomerId" VARCHAR, "Qty" INTEGER, "Revenue" DOUBLE, "Profit" DOUBLE);
  INSERT INTO sales VALUES
    (1, 10, 'C1', 2, 20, 5),
    (2, 11, 'C1', 1, 30, 10),
    (3, 12, 'C2', 4, 8, 2),
    (4, 10, 'C3', 3, 30, 6),
    (5, 11, 'C2', 2, 60, 18),
    (6, 99, 'C1', 1, 5, 1);
`

const col = (name: string, type: string): Column => ({ name, type, kind: type === 'VARCHAR' ? 'text' : 'number' })

export const TABLES: SourceTable[] = [
  { id: 'sales', name: 'Sales', relation: ident('sales'), columns: [col('SaleId', 'INTEGER'), col('ProductId', 'INTEGER'), col('CustomerId', 'VARCHAR'), col('Qty', 'INTEGER'), col('Revenue', 'DOUBLE'), col('Profit', 'DOUBLE')] },
  { id: 'products', name: 'Products', relation: ident('products'), columns: [col('ProductId', 'INTEGER'), col('Product', 'VARCHAR'), col('CategoryId', 'INTEGER'), col('Price', 'DOUBLE')] },
  { id: 'categories', name: 'Categories', relation: ident('categories'), columns: [col('CategoryId', 'INTEGER'), col('Category', 'VARCHAR')] },
  { id: 'customers', name: 'Customers', relation: ident('customers'), columns: [col('CustomerId', 'VARCHAR'), col('Region', 'VARCHAR'), col('FavouriteProduct', 'INTEGER')] },
]

const rel = (id: string, fromTable: string, fromColumn: string, toTable: string, toColumn: string, active = true): Relationship => ({
  id, fromTable, fromColumn, toTable, toColumn, cardinality: 'many-to-one', active, crossFilter: 'single',
})

export const RELATIONSHIPS: Relationship[] = [
  rel('r1', 'sales', 'ProductId', 'products', 'ProductId'),
  rel('r2', 'products', 'CategoryId', 'categories', 'CategoryId'),
  rel('r3', 'sales', 'CustomerId', 'customers', 'CustomerId'),
]

/** A second route to Products (through a customer's favourite product), which makes Products ambiguous from Sales. */
export const SECOND_ROUTE = rel('r4', 'customers', 'FavouriteProduct', 'products', 'ProductId')
