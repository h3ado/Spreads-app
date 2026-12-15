/**
 * Applies an integrity quick fix to the live workbook as ONE undo step ("Model check fix:
 * …"): cell values and formulas through the facade, names through the defined-name
 * builder, inside one undo group so Cmd/Ctrl+Z reverts all of it.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { IUndoRedoService } from '@univerjs/presets'
import type { IntegrityFix } from './types'

let fixCount = 0

export function applyIntegrityFix(injector: Injector, api: FUniver, fix: IntegrityFix): void {
  const workbook = api.getActiveWorkbook()
  if (!workbook) throw new Error('No workbook is open.')
  const sheets = new Map(workbook.getSheets().map((s) => [s.getSheetId(), s]))
  for (const edit of fix.edits) if (!sheets.has(edit.sheetId)) throw new Error('The sheet this fix is for no longer exists.')
  const undo = injector.get(IUndoRedoService)
  const group = undo.beginUndoRedoGroup(workbook.getId(), `integrity-fix-${++fixCount}`, 'append')
  try {
    for (const name of fix.names ?? []) {
      if (workbook.getDefinedName(name.name)) continue
      // The builder adds the leading "=" itself.
      workbook.insertDefinedNameBuilder(workbook.newDefinedNameBuilder().setName(name.name).setFormula(name.ref.replace(/^=/, '')).setComment('Circularity switch (Model Check fix)').build())
    }
    for (const edit of fix.edits) {
      const range = sheets.get(edit.sheetId)!.getRange(edit.row, edit.column)
      if (typeof edit.value === 'string' && edit.value.startsWith('=')) range.setFormula(edit.value)
      else range.setValue(edit.value)
    }
  } finally {
    group.dispose()
  }
}
