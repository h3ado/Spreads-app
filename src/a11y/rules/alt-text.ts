/**
 * Missing alternative text (Excel: Error). Pictures, charts, shapes, linked
 * pictures and slicers need a description a screen reader can read, unless they
 * are marked as decorative.
 *
 * Alt text lives on the drawing itself (`description`, Univer's drawing field, and
 * the `descr` attribute of `xdr:cNvPr` in .xlsx); `decorative: true` is Excel's
 * "Mark as decorative". Form controls are left out (their caption or linked cell is
 * what is read), and so are shapes and text boxes holding text (the text is read).
 */
import type { A11yIssue, ObjectKind } from '../model'
import { type A11ySnapshot, contextOf, type StoredDrawing } from './context'

const IMAGE = 0

interface Classified {
  kind: ObjectKind
  name: string
}

/** What a stored drawing is, for the rule; null for objects that need no alt text. */
export function classifyDrawing(drawing: StoredDrawing): Classified | null {
  const data = (drawing.data ?? {}) as { spec?: { title?: string | null; type?: string }; object?: { type?: string; name?: string; text?: { text?: string } | null }; slicer?: { title?: string; column?: string } }
  if (drawing.componentKey === 'sheet-chart') {
    const type = data.spec?.type
    return { kind: 'chart', name: data.spec?.title || (type ? `${type[0].toUpperCase()}${type.slice(1)} chart` : 'Chart') }
  }
  if (drawing.componentKey === 'sheet-data-slicer') return { kind: 'slicer', name: data.slicer?.title || data.slicer?.column || 'Slicer' }
  if (drawing.componentKey === 'sheet-object') {
    const object = data.object
    if (!object || object.type === 'control') return null
    if (object.type === 'picture') return { kind: 'linked picture', name: object.name || 'Linked picture' }
    if (object.type === 'shape') {
      if (object.text?.text?.trim()) return null
      return { kind: 'shape', name: object.name || 'Shape' }
    }
    return null
  }
  if (drawing.drawingType === IMAGE) return { kind: 'picture', name: drawing.title || drawing.name || 'Picture' }
  return null
}

export function hasAltText(drawing: StoredDrawing): boolean {
  return drawing.decorative === true || (typeof drawing.description === 'string' && drawing.description.trim() !== '')
}

export function altTextRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const issues: A11yIssue[] = []
  for (const sheet of ctx.sheets) {
    for (const drawing of ctx.drawings(sheet.id)) {
      const what = classifyDrawing(drawing)
      if (!what || hasAltText(drawing)) continue
      issues.push({
        id: `alt-text:${sheet.id}:${drawing.drawingId}`,
        rule: 'alt-text',
        severity: 'error',
        sheetId: sheet.id,
        objectId: drawing.drawingId,
        target: what.name,
        message: `The ${what.kind} "${what.name}" has no alternative text.`,
        howToFix: `Describe what the ${what.kind} shows in one or two sentences (for a chart: the trend or the point it makes), or mark it as decorative if it adds nothing.`,
        fix: { kind: 'altText', objectKind: what.kind },
      })
    }
  }
  return issues
}
