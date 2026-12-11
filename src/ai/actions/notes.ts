/**
 * "Insert as a note sheet": the explanation Claude wrote, as a new sheet of plain
 * text (headings bold, one paragraph or bullet per row), added as one undo step
 * through the normal write path. Started by the user's click, so no proposal.
 */
import { parseMarkdown, type Inline } from '../markdown'
import type { ToolContext } from '../tools/read'
import { applyChanges, prepareChange, settle } from '../tools/write'
import { activeWorkbook, ToolError } from '../tools/workbook'

const MAX_LINES = 400
const MAX_CHARS = 2000

function plain(nodes: Inline[]): string {
  return nodes.map((node) => ('children' in node ? plain(node.children) : node.text)).join('')
}

/** The explanation as rows: [text, role]. */
export function noteLines(markdown: string): Array<[string, 'header' | 'label']> {
  const rows: Array<[string, 'header' | 'label']> = []
  for (const block of parseMarkdown(markdown)) {
    if (block.type === 'heading') rows.push([plain(block.children), 'header'])
    else if (block.type === 'paragraph') {
      // One row per line; a line that is only bold text ("**Inputs**") reads as a heading.
      const lead = block.children[0]?.type === 'strong' ? plain([block.children[0]]).trim() : null
      plain(block.children).split('\n').forEach((line, i) => rows.push([line, i === 0 && lead !== null && line.trim() === lead ? 'header' : 'label']))
    } else if (block.type === 'list') block.items.forEach((item, i) => rows.push([`${block.ordered ? `${i + 1}.` : '•'} ${plain(item)}`, 'label']))
    else if (block.type === 'code') block.text.split('\n').forEach((line) => rows.push([line, 'label']))
    else if (block.type === 'table') {
      rows.push([block.header.map(plain).join(' | '), 'header'])
      block.rows.forEach((row) => rows.push([row.map(plain).join(' | '), 'label']))
    }
  }
  return rows
    .filter(([text]) => text.trim())
    .slice(0, MAX_LINES)
    // Text, never a formula: a line that starts with "=" (a formula quoted in the explanation) gets a leading space.
    .map(([text, role]) => [(text.startsWith('=') ? ` ${text}` : text).slice(0, MAX_CHARS + 1), role])
}

/** Writes the explanation to a new sheet ("Notes", or "Notes 2"…) and returns its name. */
export async function insertNoteSheet(ctx: ToolContext, markdown: string, title = 'Notes'): Promise<string> {
  const rows = noteLines(markdown)
  if (!rows.length) throw new ToolError('There is no text to insert.')
  const taken = new Set(activeWorkbook(ctx.univerAPI).getSheets().map((s) => s.getSheetName().toLowerCase()))
  let name = title
  for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${title} ${n}`
  const sections: Array<{ range: string; role: string; values: string[][] }> = [{ range: 'A1', role: 'title', values: [[title === 'Notes' ? 'Workbook notes' : title]] }]
  // Consecutive rows of one role form one section.
  rows.forEach(([text, role], i) => {
    const last = sections[sections.length - 1]
    const row = i + 3
    if (last.role === role && last.range.startsWith('A') && Number(/\d+$/.exec(last.range)![0]) === row - 1) {
      last.values.push([text])
      last.range = `${last.range.split(':')[0]}:A${row}`
    } else sections.push({ range: `A${row}:A${row}`, role, values: [[text]] })
  })
  const change = prepareChange(ctx, `notes-${Date.now()}`, 'build_sheet', { sheet: name, sections, column_widths: [{ column: 'A', width: 760 }] })
  const [outcome] = await applyChanges(ctx, [change])
  if (!outcome?.ok) throw new ToolError(outcome?.message ?? 'The note sheet could not be added.')
  await settle(ctx.univerAPI)
  return name
}
