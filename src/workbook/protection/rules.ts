/**
 * Which Univer commands a protected sheet or workbook refuses. Pure.
 *
 * Classified by command id: `edit` changes cell contents (refused on locked
 * cells), `format` changes cell formatting (refused on locked cells unless
 * "Format cells" is allowed), the rest map to one of Excel's "Allow all users
 * to" switches, and `structure` is workbook structure protection.
 */
import type { SheetAction } from './model'

export type Requirement =
  | { kind: 'edit' }
  | { kind: 'format' }
  | { kind: 'action'; action: SheetAction }
  | { kind: 'structure' }

const EDIT = [
  /^sheet\.command\.set-range-values$/,
  /^sheet\.command\.clear-selection-(content|all)$/,
  /^sheet\.command\.auto-clear-content$/,
  /^sheet\.command\.auto-fill$/,
  /^sheet\.command\.(optional-)?paste/,
  /^sheet\.command\.copy-(down|right)$/,
  /^sheet\.command\.refill$/,
  /^sheet\.command\.move-range/,
  /^sheet\.command\.move-rows/,
  /^sheet\.command\.move-cols/,
  /^sheet\.command\.text-to-number$/,
  /^sheet\.command\.split-text-to-columns$/,
  /^sheet\.command\.toggle-cell-checkbox$/,
  /^sheet\.command\.(add|remove)-worksheet-merge/,
  /^sheet\.command\.delete-range-move-/,
  /^sheet\.command\.insert-range-move-/,
  /^sheet\.operation\.set-cell-edit-visible/,
]

const FORMAT = [
  /^sheet\.command\.set-(style|bold|italic|underline|stroke|overline|font-family|font-size|text-color|background-color|horizontal-text-align|vertical-text-align|text-wrap|text-rotation|shrink-to-fit|border.*)$/,
  /^sheet\.command\.set-range-(bold|italic|underline|stroke|subscript|superscript|font-family|fontsize|font-increase|font-decrease|text-color)$/,
  /^sheet\.command\.reset-(background-color|text-color|range-text-color)$/,
  /^sheet\.command\.clear-selection-format$/,
  /^sheet\.command\.apply-format-painter$/,
  /^sheet\.command\.paste-format$/,
  /^sheet\.command\.numfmt\./,
  /^sheet\.command\.(add|set|delete)-numfmt/,
  /^workbook\.command\.apply-cell-style$/,
]

const ACTIONS: Array<[RegExp, SheetAction]> = [
  [/^sheet\.command\.(set-worksheet-col-width|delta-column-width|set-col-hidden|set-col-visible-on-cols|set-selected-cols-visible|set-col-auto-width|set-col-is-auto-width|hide-col-confirm)$/, 'formatColumns'],
  [/^sheet\.command\.(set-row-height|delta-row-height|set-rows-hidden|set-specific-rows-visible|set-selected-rows-visible|set-row-is-auto-height|hide-row-confirm)$/, 'formatRows'],
  [/^sheet\.command\.insert-(col|multi-cols)/, 'insertColumns'],
  [/^sheet\.command\.insert-(row|multi-rows)/, 'insertRows'],
  [/^sheet\.command\.remove-col/, 'deleteColumns'],
  [/^sheet\.command\.remove-row/, 'deleteRows'],
  [/^sheet\.(operation\.insert-hyper-link|command\.(add|update)-hyper-link)/, 'insertHyperlinks'],
  [/^sheet\.command\.sort-range/, 'sort'],
  [/^sheet\.command\.(set-filter-criteria|clear-filter-criteria|smart-toggle-filter|set-filter-range|remove-sheet-filter|re-calc-filter)$/, 'autoFilter'],
  [/^sheet\.command\.(insert-float-image|insert-sheet-image|remove-sheet-image|set-sheet-image|delete-drawing|group-sheet-image|ungroup-sheet-image|move-drawings|set-drawing-arrange)/, 'objects'],
]

const STRUCTURE = [
  /^sheet\.command\.insert-sheet$/,
  /^sheet\.command\.remove-sheet/,
  /^sheet\.command\.copy-sheet$/,
  /^sheet\.command\.set-worksheet-(name|order|hidden|show)$/,
  /^sheet\.operation\.rename-sheet$/,
  /^sheet\.command\.set-tab-color$/,
]

export function requirementOf(commandId: string): Requirement | null {
  if (STRUCTURE.some((re) => re.test(commandId))) return { kind: 'structure' }
  if (EDIT.some((re) => re.test(commandId))) return { kind: 'edit' }
  if (FORMAT.some((re) => re.test(commandId))) return { kind: 'format' }
  for (const [re, action] of ACTIONS) if (re.test(commandId)) return { kind: 'action', action }
  return null
}
