/**
 * The statements that load a file into a table and write one out. Pure: the file is
 * read by the database itself from a registered browser `File`, never by this code.
 */
import type { SourceFormat } from '../model'
import { type Sql, sql } from './sql'

/** Rows the CSV reader samples to detect the delimiter, header, types and date formats. */
const CSV_SAMPLE_ROWS = 20_000

/** Which on-demand DuckDB extension a format needs, if any. */
export function extensionFor(format: SourceFormat): 'parquet' | 'json' | null {
  if (format === 'parquet') return 'parquet'
  if (format === 'json' || format === 'ndjson') return 'json'
  return null
}

/** `SELECT`-able source for a registered file. `registered` is bound as a parameter. */
export function readerSql(registered: string, format: SourceFormat): Sql {
  switch (format) {
    case 'csv':
      return sql`read_csv(${registered}, auto_detect = true, sample_size = ${CSV_SAMPLE_ROWS})`
    case 'tsv':
      return sql`read_csv(${registered}, auto_detect = true, delim = '\t', sample_size = ${CSV_SAMPLE_ROWS})`
    case 'parquet':
      return sql`read_parquet(${registered})`
    case 'json':
      return sql`read_json_auto(${registered})`
    case 'ndjson':
      return sql`read_json_auto(${registered}, format = 'newline_delimited')`
  }
}

export function importSql(target: Sql, registered: string, format: SourceFormat): Sql {
  return sql`CREATE OR REPLACE TABLE ${target} AS SELECT * FROM ${readerSql(registered, format)}`
}

/** Writes a table as compressed Parquet into a registered output file. */
export function exportParquetSql(source: Sql, registered: string): Sql {
  return sql`COPY ${source} TO ${registered} (FORMAT parquet, COMPRESSION zstd)`
}

export function exportCsvSql(source: Sql, registered: string): Sql {
  return sql`COPY (SELECT * FROM ${source}) TO ${registered} (FORMAT csv, HEADER true)`
}
