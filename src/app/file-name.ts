/**
 * The rule for a workbook's new name in File › Rename…, the same one the desktop shell enforces
 * again (electron/core.cjs `workbookFileName`): one file name, `.sheet` added when missing, no
 * folders, no hidden names, no control or direction-override characters.
 */
const HIDDEN_CHARACTERS = /[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/
const MAX_LENGTH = 200

/** Why the typed name cannot be used, or null when it can. */
export function fileNameProblem(typed: string): string | null {
  const name = typed.trim()
  if (!name) return 'Type a name.'
  if (HIDDEN_CHARACTERS.test(name)) return 'The name has characters that cannot be used in a file name.'
  if (/[/\\:]/.test(name)) return 'A name cannot contain /, \\ or :.'
  const base = name.replace(/\.sheet$/i, '').trim()
  if (!base) return 'Type a name before .sheet.'
  if (base.startsWith('.')) return 'A name cannot start with a dot (that would hide the file).'
  if (withSheetExtension(name).length > MAX_LENGTH) return `Use at most ${MAX_LENGTH - 6} characters.`
  return null
}

/** The file name for a typed name: trimmed, with `.sheet` added when missing. */
export function withSheetExtension(typed: string): string {
  const name = typed.trim()
  return /\.sheet$/i.test(name) ? name : `${name}.sheet`
}
