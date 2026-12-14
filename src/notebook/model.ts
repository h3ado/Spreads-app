/**
 * Notebooks: document pages inside a workbook that mix prose with live
 * spreadsheet content (formulas, ranges, charts, pivots, query results), kept
 * in the `SHEET_NOTEBOOK_PLUGIN` resource:
 *
 * { version: 1, notebooks: [{ id, title, blocks: Block[] }] }
 *
 * Everything here is untrusted data (it comes from files and collaborators):
 * `readNotebooks` keeps only known fields of the right types and lengths, and
 * the views render text as text (src/notebook/markdown.ts), never as HTML.
 * References are A1 text (`Sales!B2:D20`), table names (`Table1`,
 * `Table1[Sales]`) or defined names, kept as typed; formulas are evaluated by
 * the workbook's own formula engine. Pure: no engine, no DOM.
 */
import { CHART_TYPES, type ChartType } from '../charts/catalog'

export const NOTEBOOK_RESOURCE = 'SHEET_NOTEBOOK_PLUGIN'

export type CalloutTone = 'info' | 'warning'

interface BlockBase {
  id: string
}

export interface TextBlock extends BlockBase {
  type: 'text'
  /** Markdown, with live references `{{=Sales!B2}}`, `{{Revenue}}`, `{{=SUM(B2:B9) | $#,##0}}`. */
  text: string
}

export interface FormulaBlock extends BlockBase {
  type: 'formula'
  /** With or without the leading "=". */
  formula: string
  label: string
  /** Excel number format; empty: the referenced cell's own format for a one-cell reference, otherwise General. */
  format: string
}

export interface RangeBlock extends BlockBase {
  type: 'range'
  /** `A1:C9`, `Sheet2!A1:C9`, `Table1`, `Table1[Sales]` or a defined name. */
  ref: string
  title: string
  /** Rows shown before "Show more". Default 25. */
  maxRows: number
}

export interface ChartBlock extends BlockBase {
  type: 'chart'
  /** An existing chart on a sheet (its drawing id)… */
  chartId: string
  /** …or a new chart of this range. */
  ref: string
  chartType: ChartType
  title: string
  /** Pixels. Default 320. */
  height: number
}

export interface PivotBlock extends BlockBase {
  type: 'pivot'
  pivotId: string
  title: string
  maxRows: number
}

export interface QueryBlock extends BlockBase {
  type: 'query'
  queryId: string
  title: string
  maxRows: number
}

export interface DividerBlock extends BlockBase {
  type: 'divider'
}

export interface CalloutBlock extends BlockBase {
  type: 'callout'
  tone: CalloutTone
  /** Markdown, like a text block. */
  text: string
}

export type Block = TextBlock | FormulaBlock | RangeBlock | ChartBlock | PivotBlock | QueryBlock | DividerBlock | CalloutBlock
export type BlockType = Block['type']

export interface Notebook {
  id: string
  title: string
  blocks: Block[]
}

export interface NotebooksState {
  version: 1
  notebooks: Notebook[]
}

export const BLOCK_TYPES: Array<{ type: BlockType; label: string; description: string }> = [
  { type: 'text', label: 'Text', description: 'Markdown with live values: {{=A1*2}} or {{Revenue}}' },
  { type: 'formula', label: 'Formula', description: 'One live number with a label and format' },
  { type: 'range', label: 'Range or table', description: 'A live table of cells, an Excel table or a name' },
  { type: 'chart', label: 'Chart', description: 'A chart from a sheet, or a new one of a range' },
  { type: 'pivot', label: 'PivotTable', description: 'The result of a pivot table' },
  { type: 'query', label: 'Query', description: 'The result of a query loaded to a sheet' },
  { type: 'callout', label: 'Callout', description: 'An info or warning note' },
  { type: 'divider', label: 'Divider', description: 'A horizontal line' },
]

export const BLOCK_LABELS: Record<BlockType, string> = Object.fromEntries(BLOCK_TYPES.map((t) => [t.type, t.label])) as Record<BlockType, string>

/** Chart types offered for a new chart of a range (the ones that read a plain table well). */
export const NOTEBOOK_CHART_TYPES: ChartType[] = ['column', 'bar', 'line', 'area', 'pie', 'scatter', 'combo', 'waterfall', 'funnel']

export const DEFAULT_MAX_ROWS = 25
export const DEFAULT_CHART_HEIGHT = 320

/** Limits that keep a hostile file or collaborator from making the page unusable. */
export const LIMITS = { notebooks: 50, blocks: 500, text: 100_000, short: 500, formula: 8_000 }

export const emptyNotebooks = (): NotebooksState => ({ version: 1, notebooks: [] })

let counter = 0
export function newId(prefix: 'nb' | 'blk'): string {
  counter = (counter + 1) % 1_000_000
  return `${prefix}-${Date.now().toString(36)}${counter.toString(36)}${Math.random().toString(36).slice(2, 6)}`
}

/** A fresh block of a type, with defaults. */
export function newBlock(type: BlockType, patch: Partial<Block> = {}): Block {
  const id = newId('blk')
  const base: Record<BlockType, Block> = {
    text: { id, type: 'text', text: '' },
    formula: { id, type: 'formula', formula: '', label: '', format: '' },
    range: { id, type: 'range', ref: '', title: '', maxRows: DEFAULT_MAX_ROWS },
    chart: { id, type: 'chart', chartId: '', ref: '', chartType: 'column', title: '', height: DEFAULT_CHART_HEIGHT },
    pivot: { id, type: 'pivot', pivotId: '', title: '', maxRows: DEFAULT_MAX_ROWS },
    query: { id, type: 'query', queryId: '', title: '', maxRows: DEFAULT_MAX_ROWS },
    divider: { id, type: 'divider' },
    callout: { id, type: 'callout', tone: 'info', text: '' },
  }
  return readBlock({ ...base[type], ...patch, type }) ?? base[type]
}

export function newNotebook(title = 'Notebook', blocks: Block[] = []): Notebook {
  return { id: newId('nb'), title, blocks }
}

// ------------------------------------------------------------------ reading stored data defensively

const isObject = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

/** Text without NUL and with a length cap. */
function str(value: unknown, max: number = LIMITS.short): string {
  if (typeof value !== 'string') return ''
  // eslint-disable-next-line no-control-regex
  return value.replace(/\u0000/g, '').slice(0, max)
}

const ID = /^[A-Za-z0-9_.:-]{1,80}$/
function id(value: unknown): string | null {
  return typeof value === 'string' && ID.test(value) ? value : null
}

function count(value: unknown, fallback: number, min: number, max: number): number {
  const n = Number(value)
  return Number.isFinite(n) ? Math.min(max, Math.max(min, Math.round(n))) : fallback
}

export function readBlock(raw: unknown): Block | null {
  if (!isObject(raw)) return null
  const blockId = id(raw.id)
  if (!blockId) return null
  switch (raw.type) {
    case 'text':
      return { id: blockId, type: 'text', text: str(raw.text, LIMITS.text) }
    case 'formula':
      return { id: blockId, type: 'formula', formula: str(raw.formula, LIMITS.formula), label: str(raw.label), format: str(raw.format, 200) }
    case 'range':
      return { id: blockId, type: 'range', ref: str(raw.ref), title: str(raw.title), maxRows: count(raw.maxRows, DEFAULT_MAX_ROWS, 1, 1000) }
    case 'chart': {
      const chartType = (CHART_TYPES as readonly string[]).includes(raw.chartType as string) ? raw.chartType as ChartType : 'column'
      return {
        id: blockId, type: 'chart', chartId: id(raw.chartId) ?? '', ref: str(raw.ref), chartType,
        title: str(raw.title), height: count(raw.height, DEFAULT_CHART_HEIGHT, 120, 1200),
      }
    }
    case 'pivot':
      return { id: blockId, type: 'pivot', pivotId: id(raw.pivotId) ?? '', title: str(raw.title), maxRows: count(raw.maxRows, DEFAULT_MAX_ROWS, 1, 1000) }
    case 'query':
      return { id: blockId, type: 'query', queryId: id(raw.queryId) ?? '', title: str(raw.title), maxRows: count(raw.maxRows, DEFAULT_MAX_ROWS, 1, 1000) }
    case 'divider':
      return { id: blockId, type: 'divider' }
    case 'callout':
      return { id: blockId, type: 'callout', tone: raw.tone === 'warning' ? 'warning' : 'info', text: str(raw.text, LIMITS.text) }
    default:
      return null
  }
}

export function readNotebook(raw: unknown): Notebook | null {
  if (!isObject(raw)) return null
  const notebookId = id(raw.id)
  if (!notebookId) return null
  const seen = new Set<string>()
  const blocks: Block[] = []
  for (const item of Array.isArray(raw.blocks) ? raw.blocks.slice(0, LIMITS.blocks) : []) {
    const block = readBlock(item)
    if (!block || seen.has(block.id)) continue
    seen.add(block.id)
    blocks.push(block)
  }
  return { id: notebookId, title: str(raw.title, 200) || 'Notebook', blocks }
}

export function readNotebooks(value: unknown): NotebooksState {
  const raw = isObject(value) ? value : null
  if (!raw || !Array.isArray(raw.notebooks)) return emptyNotebooks()
  const seen = new Set<string>()
  const notebooks: Notebook[] = []
  for (const item of raw.notebooks.slice(0, LIMITS.notebooks)) {
    const notebook = readNotebook(item)
    if (!notebook || seen.has(notebook.id)) continue
    seen.add(notebook.id)
    notebooks.push(notebook)
  }
  return { version: 1, notebooks }
}

// ------------------------------------------------------------------ edits (pure)

export function moveBlock(notebook: Notebook, blockId: string, delta: number): Notebook {
  const from = notebook.blocks.findIndex((b) => b.id === blockId)
  if (from < 0) return notebook
  const to = Math.max(0, Math.min(notebook.blocks.length - 1, from + delta))
  if (to === from) return notebook
  const blocks = notebook.blocks.slice()
  const [block] = blocks.splice(from, 1)
  blocks.splice(to, 0, block)
  return { ...notebook, blocks }
}

export function insertBlock(notebook: Notebook, block: Block, index: number): Notebook {
  const blocks = notebook.blocks.slice()
  blocks.splice(Math.max(0, Math.min(blocks.length, index)), 0, block)
  return { ...notebook, blocks }
}

export function updateBlock(notebook: Notebook, blockId: string, patch: Partial<Block>): Notebook {
  return {
    ...notebook,
    blocks: notebook.blocks.map((block) => (block.id === blockId ? readBlock({ ...block, ...patch, id: block.id, type: block.type }) ?? block : block)),
  }
}

export function removeBlock(notebook: Notebook, blockId: string): Notebook {
  return { ...notebook, blocks: notebook.blocks.filter((block) => block.id !== blockId) }
}
