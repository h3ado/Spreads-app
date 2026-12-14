/**
 * The phone layout's cell editor: a full-width sheet that sits just above the on-screen
 * keyboard (the visual viewport says where that is), with the cell's formula or value,
 * the keyboard that fits it (numbers for a number cell), and Done / Cancel.
 * Enter is Done (Shift+Enter a new line), Esc is Cancel.
 */
import { useEffect, useId, useRef, useState } from 'react'
import { editorSeed, type EditorCell, type EditorInputMode, inputModeFor, MAX_CELL_CHARS, parseEditorInput, type EditorResult } from '../editor-value'

export interface EditorSheetProps {
  cellRef: string
  sheetName: string
  cell: EditorCell
  onDone: (result: EditorResult) => void
  onCancel: () => void
}

/** Px of the layout viewport the on-screen keyboard covers (0 without one). */
function keyboardInset(): number {
  const viewport = typeof window !== 'undefined' ? window.visualViewport : null
  if (!viewport) return 0
  return Math.max(0, Math.round(window.innerHeight - viewport.height - viewport.offsetTop))
}

export function EditorSheet({ cellRef, sheetName, cell, onDone, onCancel }: EditorSheetProps) {
  const [seed] = useState(() => editorSeed(cell))
  const [text, setText] = useState(seed.text)
  const [keyboard, setKeyboard] = useState<EditorInputMode>(seed.inputMode)
  const [inset, setInset] = useState(keyboardInset)
  const input = useRef<HTMLTextAreaElement>(null)
  const id = useId()

  useEffect(() => {
    const field = input.current
    const opener0 = document.activeElement
    field?.focus({ preventScroll: true })
    field?.setSelectionRange(field.value.length, field.value.length)
    // Focus goes back to what opened the editor (the Edit button, the grid) when it closes.
    const opener = opener0 instanceof HTMLElement ? opener0 : null
    const viewport = window.visualViewport
    const follow = () => setInset(keyboardInset())
    viewport?.addEventListener('resize', follow)
    viewport?.addEventListener('scroll', follow)
    return () => {
      viewport?.removeEventListener('resize', follow)
      viewport?.removeEventListener('scroll', follow)
      if (opener?.isConnected) opener.focus({ preventScroll: true })
    }
  }, [])

  const done = () => onDone(parseEditorInput(text))
  const preview = parseEditorInput(text)
  const hint = preview.kind === 'formula' ? 'Formula' : preview.kind === 'number' ? 'Number' : preview.kind === 'boolean' ? 'TRUE/FALSE' : preview.kind === 'empty' ? 'Clears the cell' : 'Text'

  return (
    <div className="ph-editor-scrim">
      <div
        className="ph-editor"
        role="dialog"
        aria-modal="true"
        aria-labelledby={id}
        style={{ bottom: `${inset}px` }}
        onKeyDown={(event) => {
          if (event.key === 'Escape') {
            event.preventDefault()
            event.stopPropagation()
            onCancel()
          }
        }}
      >
        <div className="ph-editor__head">
          <h2 id={id} className="ph-editor__title">Edit {sheetName ? <span className="ph-editor__sheet">{sheetName}!</span> : null}{cellRef}</h2>
          <span className="ph-editor__kind" aria-live="polite">{hint}</span>
        </div>
        <textarea
          ref={input}
          className="ph-editor__input"
          aria-label={`Value or formula for ${cellRef}`}
          value={text}
          rows={2}
          maxLength={MAX_CELL_CHARS}
          inputMode={keyboard}
          enterKeyHint="done"
          autoCapitalize="off"
          autoCorrect="off"
          spellCheck={false}
          onChange={(event) => {
            setText(event.target.value)
            if (seed.inputMode === 'decimal') setKeyboard(inputModeFor(event.target.value, seed.inputMode))
          }}
          onKeyDown={(event) => {
            if (event.key === 'Enter' && !event.shiftKey && !event.nativeEvent.isComposing) {
              event.preventDefault()
              done()
            }
          }}
        />
        <div className="ph-editor__bar">
          <button type="button" className="ph-button ph-button--quiet" onClick={() => {
            setText((current) => (current.startsWith('=') ? current : `=${current}`))
            setKeyboard('text')
            input.current?.focus()
          }}>=</button>
          <button
            type="button"
            className="ph-button ph-button--quiet"
            aria-pressed={keyboard === 'decimal'}
            title="Number keyboard"
            onClick={() => {
              setKeyboard((current) => (current === 'decimal' ? 'text' : 'decimal'))
              input.current?.focus()
            }}
          >
            123
          </button>
          <span className="ph-editor__spacer" />
          <button type="button" className="ph-button" onClick={onCancel}>Cancel</button>
          <button type="button" className="ph-button ph-button--primary" onClick={done}>Done</button>
        </div>
      </div>
    </div>
  )
}
