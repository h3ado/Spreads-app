/**
 * Ribbon icons for buttons that used to share one picture with a neighbour
 * (the five data-sheet buttons, Print and Export PDF, New and Show Comments,
 * Share and Open Shared…) or had none (Suggestions). Same drawing style as the
 * feature icons: 16×16, 1.2 stroke in the current colour.
 *
 * Registered once from setup.ts; menu items name these keys. Icons the kit in src/icons draws
 * (many-coloured, 16 and 32 px) take precedence over these and over Univer's own.
 */
import { createElement } from 'react'
import type { FUniver, Univer } from '@univerjs/presets'
import { IconManager } from '@univerjs/preset-sheets-core'
import { installIconKit } from '../icons'

type El = ReturnType<typeof createElement>

const svg = (...children: El[]) => () =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
let n = 0
const p = (d: string, extra: Record<string, unknown> = {}) => createElement('path', { key: n++, d, ...extra })
const circle = (cx: number, cy: number, r: number, extra: Record<string, unknown> = {}) => createElement('circle', { key: n++, cx, cy, r, ...extra })
/** A small database drum, top-left of the icon. */
const drum = () => [createElement('ellipse', { key: n++, cx: 6, cy: 3.5, rx: 4, ry: 1.5 }), p('M2 3.5v7c0 .8 1.8 1.5 4 1.5s4-.7 4-1.5v-7')]

export const EXTRA_ICONS: Record<string, () => El> = {
  // Data tab: data tables and data sheets
  'sheet-data-import-icon': svg(...drum(), p('M12.5 7.5v6M10 11l2.5 2.5L15 11')),
  'bigsheet-open-icon': svg(p('M1.5 4h4l1.5 1.5h7.5v8h-13z'), p('M4 9h8M4 11.5h8M8 7.5v6', { strokeWidth: 0.9 })),
  'bigsheet-convert-icon': svg(...drum(), p('M10.5 9h4v5h-4zM10.5 11.5h4', { strokeWidth: 1 })),
  'bigsheet-export-icon': svg(p('M3 1.5h6l3 3v4'), p('M3 1.5v13h5'), p('M9 1.5v3h3'), p('M12 10v4.5M9.5 12l2.5-2.5 2.5 2.5')),
  'sheet-data-pivot-refresh-icon': svg(p('M2 2h8v8H2zM2 5h8M5 2v8', { strokeWidth: 1 }), p('M14.5 11.5a3 3 0 1 1-.9-2.1M14.5 8v1.6h-1.6')),
  // PivotTable Analyze: calculated field (fx over a column), calculated item (fx over a row), refresh when data changes
  'sheet-data-calc-field-icon': svg(p('M2 2h12v12H2z', { strokeWidth: 1 }), p('M9.5 2v12', { strokeWidth: 0.9 }), p('M4.5 11.5l1-6.5c.2-1 .9-1.3 1.8-1M3.8 7.5h3', { strokeWidth: 1.1 })),
  'sheet-data-calc-item-icon': svg(p('M2 2h12v12H2z', { strokeWidth: 1 }), p('M2 9.5h12', { strokeWidth: 0.9 }), p('M5 8l.8-4.5c.2-.8.7-1 1.4-.8M4.5 5.5h2.4', { strokeWidth: 1.1 })),
  'sheet-data-auto-refresh-icon': svg(p('M2 2h8v8H2zM2 5h8M5 2v8', { strokeWidth: 1 }), p('M13.6 9.4a3 3 0 1 0 .9 2.1'), p('M14.5 9.2l-.9 1.5-1.5-.8', { strokeWidth: 1 }), p('M10.8 11.4l.9.9 1.6-1.8', { strokeWidth: 1 })),
  'query-icon-refresh': svg(p('M2 3h7M2 6h5M2 9h3'), p('M14.5 11a3.5 3.5 0 1 1-1-2.5M14.5 7v1.8h-1.8')),
  'sheet-tools-icon-flash-preview': svg(p('M7 1.5L3 8h3l-1 5.5 4.5-7H7z'), p('M10 11.5s1.4-2.5 3-2.5 3 2.5 3 2.5-1.4 2.5-3 2.5-3-2.5-3-2.5z', { strokeWidth: 1 }), circle(13, 11.5, 0.6, { fill: 'currentColor' })),
  'suggest-icon': svg(p('M8 1.5a4.5 4.5 0 0 0-2.5 8.2V11.5h5V9.7A4.5 4.5 0 0 0 8 1.5z'), p('M6 13.5h4M7 15h2')),
  // Page Layout
  'print-pdf-icon': svg(p('M3.5 1.5h6l3 3v10h-9z'), p('M9.5 1.5v3h3'), p('M5.5 9.5c1.5-.5 3.5-2.5 3-4s-1.7.3-1 2.3 2 3.4 3 3.2-.7-1.3-5 0z', { strokeWidth: 0.9 })),
  // View: dashboard input cells
  'dashboard-unmark-icon': svg(p('M2 4.5h12v7H2z'), p('M5 8h4'), p('M10.5 6.5l2.5 3M13 6.5l-2.5 3', { strokeWidth: 1 })),
  // Help: Report a Problem (a page with a warning mark) and Error Log (a list with a mark)
  'diagnostics-report-icon': svg(p('M3.5 1.5h6l3 3v10h-9z'), p('M9.5 1.5v3h3'), p('M8 6.5v3.2'), circle(8, 11.6, 0.5, { fill: 'currentColor' })),
  'diagnostics-log-icon': svg(p('M5.5 3.5h8M5.5 8h8M5.5 12.5h8'), p('M2 2.5l1.5 2M3.5 2.5L2 4.5', { strokeWidth: 1 }), circle(2.7, 8, 0.6, { fill: 'currentColor' }), circle(2.7, 12.5, 0.6, { fill: 'currentColor' })),
  // Review
  'wb-comment-add-icon': svg(p('M2.5 3h11v7.5H7L4 13v-2.5H2.5z'), p('M8 4.8v4M6 6.8h4')),
  'wb-comment-show-icon': svg(p('M1.5 2h9v6H6L3.5 10V8h-2z'), p('M12.5 5.5h2V12h-1.5v1.8L10.6 12H6.5v-2')),
  'wb-cell-lock-icon': svg(p('M1.5 1.5h7v7h-7z', { strokeDasharray: '1.5 1.2' }), p('M8.5 9.5h6v5h-6z'), p('M9.8 9.5V8.3a1.7 1.7 0 0 1 3.4 0v1.2')),
  // The Excel ribbon names every button and shows an icon beside it; these three had none.
  'linked-selector-icon': svg(p('M2 3.5h12v9H2z'), p('M4.5 6.5h3M4.5 9.5h5', { strokeWidth: 0.9 }), p('M11 6.5l1 1 1.5-2', { strokeWidth: 1 })),
  'suggest-totals-icon': svg(p('M2 2h12v12H2z'), p('M2 10.5h12'), p('M5 12.3h1.5M9.5 12.3h2.5', { strokeWidth: 0.9 }), p('M4.5 4.5h2M9.5 4.5h2M4.5 7.2h2M9.5 7.2h2', { strokeWidth: 0.8 })),
  'collab-open-shared-icon': svg(p('M1.5 4h4l1.5 1.5h7.5v8h-13z'), circle(8, 8.6, 1.2), p('M5.6 12.4c.4-1.3 1.3-2 2.4-2s2 .7 2.4 2')),
}

export function installExtraIcons({ univer }: { univer: Univer; univerAPI: FUniver }): () => void {
  const icons = univer.__getInjector().get(IconManager)
  const disposables = Object.entries(EXTRA_ICONS).map(([key, icon]) => icons.register(key, icon))
  // The icon kit (src/icons) answers first for every key it draws, Univer's own included.
  const uninstallKit = installIconKit(icons)
  return () => {
    uninstallKit()
    disposables.forEach((d) => d.dispose())
  }
}
