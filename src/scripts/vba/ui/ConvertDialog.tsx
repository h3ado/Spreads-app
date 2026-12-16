/**
 * Developer › Macros › Convert VBA Macros… (lazy chunk): the workbook's VBA modules read-only
 * with simple syntax colouring, the converted JavaScript draft of each, what could not be
 * converted and which lines are potentially dangerous in Excel. "Add as draft scripts" puts the
 * drafts into the script library; nothing runs. The user opens a draft in Scripts, reviews it and
 * runs it with Run (sandbox worker, one undo step).
 *
 * Everything from the file is rendered as React text (escaped); no HTML is built from it.
 */
import { useEffect, useId, useMemo, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Dialog } from '../../../workbook/ui/common'
import '../../../workbook/ui/workbook.css'
import type { ScriptsController } from '../../controller'
import { type ConvertedModule, convertProject } from '../convert'
import { type VbaModule, type VbaProject, visibleSource } from '../project'
import './convert.css'

export class ConvertVbaHost {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private version = 0
  private readonly listeners = new Set<() => void>()
  private returnFocus: HTMLElement | null = null
  open = false

  constructor(readonly controller: ScriptsController, private readonly notify: (text: string, type?: 'success' | 'warning' | 'error') => void) {}

  readonly subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  show(): void {
    if (!this.root) {
      this.element = document.createElement('div')
      this.element.className = 'vbc-root'
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host host={this} />)
    }
    if (!this.open) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.open = true
    this.changed()
  }

  close = (): void => {
    this.open = false
    this.changed()
    const back = this.returnFocus
    this.returnFocus = null
    setTimeout(() => back?.focus?.(), 0)
  }

  /** Adds the drafts to the script library (never runs them). Returns the new script names. */
  addDrafts(converted: ConvertedModule[]): string[] {
    const names: string[] = []
    for (const module of converted) {
      const entry = this.controller.create(module.scriptName, module.source)
      if (entry) names.push(entry.name)
    }
    return names
  }

  openScripts(): void {
    this.controller.openPanel()
    this.close()
  }

  say(text: string, type: 'success' | 'warning' | 'error' = 'success'): void {
    this.notify(text, type)
  }

  dispose(): void {
    this.root?.unmount()
    this.element?.remove()
    this.root = null
  }
}

function Host({ host }: { host: ConvertVbaHost }) {
  useSyncExternalStore(host.subscribe, host.getVersion)
  return host.open ? <ConvertDialog host={host} /> : null
}

function ConvertDialog({ host }: { host: ConvertVbaHost }) {
  const [state, setState] = useState<{ project: VbaProject | null; error: string | null } | null>(null)
  const [selected, setSelected] = useState<string | null>(null)
  const [tab, setTab] = useState<'source' | 'draft'>('source')
  const [added, setAdded] = useState<string[] | null>(null)
  const tabsId = useId()
  useEffect(() => {
    let live = true
    void host.controller.vba().then((result) => live && setState(result))
    return () => {
      live = false
    }
  }, [host])
  const modules = state?.project?.modules ?? []
  const converted = useMemo(() => convertProject(modules.map((m) => ({ name: m.name, source: visibleSource(m.source) }))), [modules])
  const current: VbaModule | null = modules.find((m) => m.name === selected) ?? modules.find((m) => converted.some((c) => c.module === m.name)) ?? modules[0] ?? null
  const draft = converted.find((c) => c.module === current?.name) ?? null
  const dangers = converted.flatMap((c) => c.dangers)
  const notConverted = converted.reduce((n, c) => n + c.notConverted, 0)

  const add = () => {
    const names = host.addDrafts(converted)
    setAdded(names)
    host.say(names.length ? `Added ${names.length} draft script${names.length === 1 ? '' : 's'} (${names.join(', ')}). Nothing has run: open Scripts, review, then Run.` : 'No scripts were added.', names.length ? 'success' : 'warning')
  }

  const footer = (
    <>
      <button type="button" onClick={host.close}>Close</button>
      {added?.length ? <button type="button" className="vbc-primary" onClick={() => host.openScripts()}>Open in Scripts</button> : null}
      {!added && <button type="button" className="vbc-primary" disabled={!converted.length} onClick={add}>Add {converted.length || ''} as draft script{converted.length === 1 ? '' : 's'}</button>}
    </>
  )

  if (state && !state.project) {
    return (
      <Dialog title="Convert VBA Macros" onClose={host.close} className="vbc-dialog" footer={<button type="button" onClick={host.close}>Close</button>}>
        <p>{state.error ? `The VBA project could not be read: ${state.error}` : 'This workbook has no VBA macros. Open a macro-enabled Excel file (.xlsm) to convert its macros.'}</p>
      </Dialog>
    )
  }

  return (
    <Dialog title="Convert VBA Macros" onClose={host.close} className="vbc-dialog" footer={footer}>
      <div className="vbc-stack">
        <p className="vbc-intro">VBA never runs in this app. Each module with code becomes a <strong>draft</strong> script in JavaScript for you to review; nothing runs until you open it in Scripts and press Run.{notConverted ? ` ${notConverted} statement${notConverted === 1 ? ' is' : 's are'} not converted (marked NOT CONVERTED).` : ''}</p>
        {!state && <p className="wb-muted">Reading the VBA project…</p>}
        {added && (
          <div className="vbc-note" role="status">
            {added.length ? `Added as drafts, not run: ${added.join(', ')}.` : 'No scripts were added.'}
          </div>
        )}
        {dangers.length > 0 && (
          <section className="vbc-dangers" aria-label="Potentially dangerous lines">
            <h3>Potentially dangerous in Excel ({dangers.length})</h3>
            <p className="wb-muted">These lines are never run here and are not converted. In Excel they could reach your files, other programs or the internet.</p>
            <ul>
              {dangers.map((d, i) => (
                <li key={i}><strong>{d.keyword}</strong> in {d.module}, line {d.line}: {d.reason}. <code>{d.text}</code></li>
              ))}
            </ul>
          </section>
        )}
        {modules.length > 0 && (
          <div className="vbc-main">
            <nav className="vbc-modules" aria-label="VBA modules">
              {modules.map((m) => {
                const c = converted.find((x) => x.module === m.name)
                return (
                  <button key={m.name} type="button" aria-pressed={current?.name === m.name} className="vbc-module" onClick={() => setSelected(m.name)}>
                    <span>{m.name}</span>
                    <span className="vbc-kind">{c ? `${c.procedures.length} macro${c.procedures.length === 1 ? '' : 's'}${c.notConverted ? `, ${c.notConverted} not converted` : ''}` : `${m.kind}, no code`}</span>
                  </button>
                )
              })}
            </nav>
            {current && (
              <div className="vbc-view">
                <div className="vbc-tabs" role="tablist" aria-label="Show">
                  <button type="button" role="tab" id={`${tabsId}-s`} aria-selected={tab === 'source'} aria-controls={`${tabsId}-p`} onClick={() => setTab('source')}>VBA source (read-only)</button>
                  <button type="button" role="tab" id={`${tabsId}-d`} aria-selected={tab === 'draft'} aria-controls={`${tabsId}-p`} disabled={!draft} onClick={() => setTab('draft')}>Converted draft</button>
                </div>
                <div id={`${tabsId}-p`} role="tabpanel" aria-labelledby={`${tabsId}-${tab === 'source' ? 's' : 'd'}`} className="vbc-panel">
                  {tab === 'source' || !draft
                    ? <Code text={visibleSource(current.source)} language="vba" label={`VBA source of ${current.name}`} />
                    : <Code text={draft.source} language="js" label={`Converted draft of ${current.name}`} />}
                </div>
                {draft && draft.warnings.length > 0 && (
                  <section className="vbc-warnings" aria-label={`Conversion notes for ${current.name}`}>
                    <h3>Not converted and notes ({draft.warnings.length})</h3>
                    <ul>
                      {draft.warnings.map((w, i) => (
                        <li key={i} className={w.kind === 'not-converted' ? 'vbc-warn' : ''}>Line {w.line}: {w.message}{w.text ? <> <code>{w.text}</code></> : null}</li>
                      ))}
                    </ul>
                  </section>
                )}
              </div>
            )}
          </div>
        )}
      </div>
    </Dialog>
  )
}

const VBA_KEYWORDS = /^(sub|function|end|dim|as|set|let|if|then|else|elseif|for|each|in|to|step|next|do|loop|while|wend|until|select|case|with|exit|call|const|public|private|static|byval|byref|optional|and|or|not|mod|is|true|false|nothing|new|option|explicit|on|error|resume|goto|redim|preserve|integer|long|double|string|boolean|variant|object|range|worksheet|declare|lib|ptrsafe)$/i
const JS_KEYWORDS = /^(async|await|function|const|let|var|if|else|for|of|in|while|do|return|break|continue|true|false|null|undefined|new|throw)$/

/** Source with comments, strings, numbers and keywords coloured: React text nodes only. */
function Code({ text, language, label }: { text: string; language: 'vba' | 'js'; label: string }) {
  const lines = text.split('\n')
  return (
    <pre className="vbc-code" tabIndex={0} aria-label={label}>
      {lines.map((line, i) => (
        <div key={i} className="vbc-line">
          <span className="vbc-ln" aria-hidden="true">{i + 1}</span>
          <span>{highlight(line, language)}</span>
        </div>
      ))}
    </pre>
  )
}

function highlight(line: string, language: 'vba' | 'js') {
  const parts: Array<{ text: string; kind: string | null }> = []
  const pattern = language === 'vba'
    ? /("(?:[^"]|"")*"?)|('.*$|\bRem\b.*$)|(\b\d+(?:\.\d+)?\b)|([A-Za-z_][A-Za-z0-9_]*)/g
    : /("(?:[^"\\]|\\.)*"?|'(?:[^'\\]|\\.)*'?)|(\/\/.*$|\/\*.*?\*\/|^\s*\*.*$)|(\b\d+(?:\.\d+)?\b)|([A-Za-z_$][A-Za-z0-9_$]*)/g
  let last = 0
  for (const m of line.matchAll(pattern)) {
    const at = m.index ?? 0
    if (at > last) parts.push({ text: line.slice(last, at), kind: null })
    const kind = m[1] ? 'str' : m[2] ? (/NOT CONVERTED/.test(m[2]) ? 'nc' : 'com') : m[3] ? 'num' : (language === 'vba' ? VBA_KEYWORDS : JS_KEYWORDS).test(m[4] ?? '') ? 'kw' : null
    parts.push({ text: m[0], kind })
    last = at + m[0].length
  }
  if (last < line.length) parts.push({ text: line.slice(last), kind: null })
  return parts.map((p, i) => (p.kind ? <span key={i} className={`vbc-${p.kind}`}>{p.text}</span> : p.text))
}
