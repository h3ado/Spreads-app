/**
 * `askText`: an in-page replacement for `window.prompt`, which Electron (the desktop app) does not
 * support. Resolves to the trimmed text, or null when cancelled or left empty.
 */
import { useEffect, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import '../io/ui/io-ui.css'

function AskText({ title, label, initial, okLabel, done }: { title: string; label: string; initial: string; okLabel: string; done: (value: string | null) => void }) {
  const [value, setValue] = useState(initial)
  const input = useRef<HTMLInputElement>(null)
  useEffect(() => {
    input.current?.focus()
    input.current?.select()
  }, [])
  return (
    <div className="io-modal" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) done(null) }}>
      <form
        className="io-modal__box"
        role="dialog"
        aria-modal="true"
        aria-labelledby="sa-ask-title"
        onSubmit={(event) => {
          event.preventDefault()
          done(value.trim() || null)
        }}
        onKeyDown={(event) => {
          event.stopPropagation()
          if (event.key === 'Escape') done(null)
        }}
      >
        <h2 id="sa-ask-title">{title}</h2>
        <input ref={input} type="text" aria-label={label} autoComplete="off" spellCheck={false} value={value} onChange={(event) => setValue(event.target.value)} />
        <div className="io-modal__actions">
          <button type="button" onClick={() => done(null)}>Cancel</button>
          <button type="submit" disabled={!value.trim()}>{okLabel}</button>
        </div>
      </form>
    </div>
  )
}

export function askText(options: { title: string; label?: string; initial?: string; okLabel?: string }): Promise<string | null> {
  return new Promise((resolve) => {
    const host = document.createElement('div')
    document.body.append(host)
    const previous = document.activeElement as HTMLElement | null
    const root = createRoot(host)
    const done = (value: string | null) => {
      root.unmount()
      host.remove()
      previous?.focus?.()
      resolve(value)
    }
    root.render(<AskText title={options.title} label={options.label ?? options.title} initial={options.initial ?? ''} okLabel={options.okLabel ?? 'OK'} done={done} />)
  })
}
