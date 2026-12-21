import { useEffect, useRef, useState } from 'react'
import { fileNameProblem, withSheetExtension } from './file-name'
import '../io/ui/io-ui.css'
import { useExitRef } from './motion'

/**
 * File › Rename… (or a click on the name in the file bar). For a workbook saved to a file, the
 * file itself is renamed in its folder; otherwise only the name the window shows (and that Save
 * suggests) changes.
 */
export function RenameDialog({ name, hasFile, busy, error, onSubmit, onCancel }: {
  /** The current name, without `.sheet`. */
  name: string
  /** Whether the document is saved to a file that will be renamed. */
  hasFile: boolean
  busy: boolean
  /** Why the last attempt failed (a file of that name exists, …). */
  error: string | null
  /** The new file name, `.sheet` included. */
  onSubmit: (fileName: string) => void
  onCancel: () => void
}) {
  const [value, setValue] = useState(name)
  const input = useRef<HTMLInputElement>(null)
  useEffect(() => {
    input.current?.focus()
    input.current?.select()
  }, [])
  const problem = fileNameProblem(value)
  const unchanged = withSheetExtension(value) === withSheetExtension(name)
  // Pops in (app.css) and fades out when closed, without holding up the close (src/app/motion.ts).
  const exitRef = useExitRef()
  return (
    <div ref={exitRef} className="io-modal" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onCancel() }}>
      <form
        className="io-modal__box"
        role="dialog"
        aria-modal="true"
        aria-labelledby="app-rename-title"
        onSubmit={(event) => {
          event.preventDefault()
          if (!problem && !unchanged && !busy) onSubmit(withSheetExtension(value))
        }}
        onKeyDown={(event) => {
          // Keys typed here must not reach the grid's shortcuts.
          event.stopPropagation()
          if (event.key === 'Escape') onCancel()
        }}
      >
        <h2 id="app-rename-title">Rename</h2>
        <p>{hasFile ? 'The file is renamed in the folder it is in.' : 'This workbook is not saved to a file yet: the new name is used when you save it.'}</p>
        <input
          ref={input}
          type="text"
          aria-label="New name"
          spellCheck={false}
          autoComplete="off"
          value={value}
          onChange={(event) => setValue(event.target.value)}
        />
        {(error || (problem && value !== name)) && <p className="io-modal__error" role="alert">{error ?? problem}</p>}
        <div className="io-modal__actions">
          <button type="button" onClick={onCancel}>Cancel</button>
          <button type="submit" disabled={!!problem || unchanged || busy}>Rename</button>
        </div>
      </form>
    </div>
  )
}
