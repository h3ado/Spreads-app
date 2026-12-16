/**
 * Alt text for charts the app builds itself (the variance bridge, tornado and Monte Carlo
 * report charts, the forecast sheet's chart, ...). The accessibility checker
 * (src/a11y/rules/alt-text.ts) reads a drawing's own `description`; Univer's
 * `addFloatDomToPosition` facade passes only the drawing's data, so a builder puts the text
 * in the layer's data as `altText` and the insert command moves it onto the drawing's
 * `description` before it runs. The insert stays one undo step, and the description travels
 * with the mutation (undo, save, collaboration, .xlsx `descr`).
 *
 * Charts the user inserts are left alone: the checker should still ask for their alt text.
 *
 * Eager (installed by installCharts): small, no chart code.
 */
import type { ICommandService, IDisposable } from '@univerjs/presets'
import { CHART_COMPONENT_KEY, CHART_LABELS, type ChartType } from './catalog'

/** Univer's InsertSheetDrawingCommand (every float-DOM drawing, charts included, goes through it). */
export const INSERT_SHEET_DRAWING_COMMAND = 'sheet.command.insert-sheet-image'

interface DrawingParam {
  componentKey?: string
  description?: string
  data?: unknown
}

let pending: string | null = null

/**
 * Runs `insert` (which inserts one chart through a command, for example Univer's insert-chart
 * menu command) so the chart it inserts gets `text` as its alt text.
 */
export async function withChartAltText<T>(text: string, insert: () => Promise<T> | T): Promise<T> {
  pending = text
  try {
    return await insert()
  } finally {
    pending = null
  }
}

/**
 * Moves `data.altText` (or the text of a surrounding `withChartAltText`) onto each new chart
 * drawing's `description`, unless it already has one. Mutates the command's drawings in place.
 */
export function applyChartAltText(params: { drawings?: DrawingParam[] } | undefined): void {
  for (const drawing of params?.drawings ?? []) {
    if (drawing.componentKey !== CHART_COMPONENT_KEY) continue
    const data = drawing.data as ({ altText?: unknown } & Record<string, unknown>) | undefined
    const own = typeof data?.altText === 'string' ? data.altText.trim() : ''
    if (data && 'altText' in data) {
      const { altText: _moved, ...rest } = data
      void _moved
      drawing.data = rest
    }
    const text = own || pending?.trim() || ''
    if (text && !(typeof drawing.description === 'string' && drawing.description.trim())) drawing.description = text
    if (!own && pending) pending = null // one chart per withChartAltText
  }
}

export function installChartAltText(commands: ICommandService): IDisposable {
  return commands.beforeCommandExecuted((info) => {
    if (info.id === INSERT_SHEET_DRAWING_COMMAND) applyChartAltText(info.params as { drawings?: DrawingParam[] } | undefined)
  })
}

/** "1,234.5", "-0.25": a number as the alt text says it (no units: those are in the chart). */
export function altNumber(value: number | null | undefined): string {
  if (typeof value !== 'number' || !Number.isFinite(value)) return ''
  return Number(value.toPrecision(10)).toLocaleString('en-US', { maximumFractionDigits: 2 })
}

/** A plain description of a chart from its kind and title, for builders with nothing more to say. */
export function chartAltText(type: ChartType, title: string, about?: string): string {
  const kind = `${CHART_LABELS[type] ?? 'A'} chart`
  const named = title.trim() ? `${kind} "${title.trim()}"` : kind
  return about?.trim() ? `${named}: ${about.trim()}` : `${named}.`
}
