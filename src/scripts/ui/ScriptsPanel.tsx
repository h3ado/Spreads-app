/**
 * The script editor (Developer > Scripts): a panel docked on the right with
 * the workbook's scripts, custom functions and read-only VBA modules on the
 * left, Monaco on the right, and the output below.
 */
import { type KeyboardEvent as ReactKeyboardEvent, type PointerEvent as ReactPointerEvent, useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { onColorSchemeChange, resolvedColorScheme } from '../../app/theme'
import type { ScriptsController } from '../controller'
import { DEFAULT_TIMEOUT_SECONDS } from '../model'
import { type VbaModule, type VbaProject, visibleSource } from '../vba/project'
import { monaco, monacoTheme, setupMonaco } from './monaco'
import './scripts.css'

type View = { kind: 'script'; id: string } | { kind: 'vba'; module: string } | null

const WIDTH_KEY = 'spreadsheet.scripts.panelWidth'
const SAVE_DELAY_MS = 600

function useScheme(): 'light' | 'dark' {
  const [scheme, setScheme] = useState(resolvedColorScheme)
  useEffect(() => onColorSchemeChange(() => setScheme(resolvedColorScheme())), [])
  return scheme
}

export function ScriptsPanel({ controller }: { controller: ScriptsController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const scripts = controller.scripts()
  const state = controller.state()
  const unitId = controller.unitId()
  const network = controller.networkAllowed()
  const scheme = useScheme()
  const [width, setWidth] = useState(() => Number(localStorage.getItem(WIDTH_KEY)) || 680)
  const [vba, setVba] = useState<{ project: VbaProject | null; error: string | null }>({ project: null, error: null })
  const [vbaModule, setVbaModule] = useState<string | null>(null)
  const [renaming, setRenaming] = useState<{ id: string; name: string; error: string | null } | null>(null)

  useEffect(() => {
    let live = true
    void controller.vba().then((result) => live && setVba(result))
    return () => {
      live = false
    }
  }, [controller, unitId])

  const view: View = vbaModule ? { kind: 'vba', module: vbaModule } : controller.selectedId ? { kind: 'script', id: controller.selectedId } : null
  const selected = view?.kind === 'script' ? controller.find(view.id) ?? null : null
  const module = view?.kind === 'vba' ? vba.project?.modules.find((m) => m.name === view.module) ?? null : null

  const editorRef = useRef<{ flush(): void } | null>(null)
  const select = (id: string) => {
    editorRef.current?.flush()
    setVbaModule(null)
    controller.select(id)
  }
  const run = useCallback(() => {
    editorRef.current?.flush()
    const id = controller.selectedId
    if (id && !controller.running) void controller.run(id)
  }, [controller])

  const startResize = (event: ReactPointerEvent) => {
    event.preventDefault()
    const startX = event.clientX
    const startWidth = width
    const move = (e: PointerEvent) => setWidth(Math.max(420, Math.min(window.innerWidth - 120, startWidth + startX - e.clientX)))
    const up = () => {
      window.removeEventListener('pointermove', move)
      window.removeEventListener('pointerup', up)
      setWidth((w) => {
        localStorage.setItem(WIDTH_KEY, String(w))
        return w
      })
    }
    window.addEventListener('pointermove', move)
    window.addEventListener('pointerup', up)
  }

  const toggleNetwork = (allow: boolean) => {
    if (allow && !window.confirm('Allow this workbook\'s scripts and custom functions to use the network?\n\nThey will be able to send anything in the workbook to any web site, and receive data from it. Only allow this for workbooks whose scripts you have read and trust.')) return
    controller.setAllowNetwork(allow)
  }

  const commitRename = () => {
    if (!renaming) return
    const error = controller.rename(renaming.id, renaming.name)
    if (error) setRenaming({ ...renaming, error })
    else setRenaming(null)
  }

  const remove = (id: string) => {
    const script = controller.find(id)
    if (script && window.confirm(`Delete the script "${script.name}"? (Undo brings it back.)`)) controller.remove(id)
  }

  const functions = controller.functionsState
  const recording = controller.recorder.recording

  return (
    <aside className="sc-panel" style={{ width }} aria-label="Scripts" onKeyDown={(event) => event.stopPropagation()}>
      <div className="sc-panel__resize" onPointerDown={startResize} role="separator" aria-orientation="vertical" aria-label="Resize the script editor" />
      <header className="sc-panel__header">
        <h2>Scripts</h2>
        {recording && (
          <button type="button" className="sc-recording" onClick={() => controller.stopRecording()} title="Stop recording and save the macro">
            <span className="sc-recording__dot" /> Recording… Stop
          </button>
        )}
        <span className="sc-spacer" />
        <button type="button" className="sc-icon" onClick={() => controller.closePanel()} aria-label="Close the script editor" title="Close">×</button>
      </header>
      <div className="sc-toolbar">
        <button type="button" onClick={() => controller.create()}>New</button>
        <button type="button" disabled={!selected} onClick={() => selected && controller.duplicate(selected.id)}>Duplicate</button>
        <button type="button" disabled={!selected} onClick={() => selected && setRenaming({ id: selected.id, name: selected.name, error: null })}>Rename</button>
        <button type="button" disabled={!selected} onClick={() => selected && remove(selected.id)}>Delete</button>
        <span className="sc-divider" />
        <button type="button" className="sc-primary" disabled={!selected || !!controller.running} onClick={run} title="Run the script (Ctrl/Cmd+Enter)">▶ Run</button>
        <button type="button" disabled={!controller.running} onClick={() => controller.stop()} title="Stop the running script">■ Stop</button>
        {controller.running && <span className="sc-running" role="status">Running {controller.running.name}…</span>}
      </div>
      <div className="sc-body">
        <nav className="sc-side" aria-label="Scripts in this workbook">
          <div className="sc-side__title">Scripts</div>
          <ul className="sc-list">
            {scripts.length === 0 && <li className="sc-empty">No scripts yet. Choose New, or Developer › Record Macro.</li>}
            {scripts.map((script) => (
              <li key={script.id}>
                {renaming?.id === script.id ? (
                  <div className="sc-rename">
                    <input
                      autoFocus
                      value={renaming.name}
                      aria-label="Script name"
                      onChange={(e) => setRenaming({ ...renaming, name: e.target.value, error: null })}
                      onKeyDown={(e: ReactKeyboardEvent) => {
                        if (e.key === 'Enter') commitRename()
                        else if (e.key === 'Escape') setRenaming(null)
                      }}
                      onBlur={commitRename}
                    />
                    {renaming.error && <div className="sc-error">{renaming.error}</div>}
                  </div>
                ) : (
                  <button
                    type="button"
                    className={`sc-item${view?.kind === 'script' && view.id === script.id ? ' sc-item--selected' : ''}`}
                    onClick={() => select(script.id)}
                    onDoubleClick={() => setRenaming({ id: script.id, name: script.name, error: null })}
                    title="Double-click to rename. A form-control Button whose macro is this name runs it."
                  >
                    {script.name}
                    {script.source.includes('@customfunction') && <span className="sc-tag">fx</span>}
                  </button>
                )}
              </li>
            ))}
          </ul>
          {(functions.functions.length > 0 || functions.errors.length > 0 || functions.clashes.length > 0) && (
            <>
              <div className="sc-side__title">Custom functions</div>
              <ul className="sc-list sc-functions">
                {functions.functions.map((f) => (
                  <li key={f.name} title={`${f.description || ''}\nDefined in ${f.script}`}>
                    <code>={f.name}({f.params.map((p) => (p.optional ? `[${p.name}]` : p.name)).join(', ')})</code>
                    {controller.udfs.lastErrors.get(f.name) && <div className="sc-error">{controller.udfs.lastErrors.get(f.name)}</div>}
                  </li>
                ))}
                {functions.clashes.map((name) => <li key={`clash-${name}`} className="sc-error">{name}: a built-in function has this name</li>)}
                {functions.errors.map((e, i) => <li key={`err-${i}`} className="sc-error">{e.script ? `${e.script}: ` : ''}{e.message}{e.line ? ` (line ${e.line})` : ''}</li>)}
              </ul>
            </>
          )}
          {(vba.project || vba.error) && (
            <>
              <div className="sc-side__title" title="Macros from the Excel file. They never run here; they are written back when you export as .xlsm.">VBA (read-only)</div>
              {vba.error && <div className="sc-error">{vba.error}</div>}
              <ul className="sc-list">
                {vba.project?.modules.map((m) => (
                  <li key={m.name}>
                    <button type="button" className={`sc-item${view?.kind === 'vba' && view.module === m.name ? ' sc-item--selected' : ''}`} onClick={() => { editorRef.current?.flush(); setVbaModule(m.name) }}>
                      {m.name} <span className="sc-kind">{m.kind}</span>
                    </button>
                  </li>
                ))}
              </ul>
            </>
          )}
          <div className="sc-side__title">Settings</div>
          <label className="sc-check">
            <input type="checkbox" checked={network} onChange={(e) => toggleNetwork(e.target.checked)} disabled={!unitId} />
            Allow network for this workbook's scripts (this session)
          </label>
          {network && <div className="sc-warning" role="note">Network is ON until you close the app or the scripts change: scripts and custom functions in this workbook can send its contents to any web site. Turn it off unless you trust them.</div>}
          {unitId && !controller.scriptsEnabled(unitId) && (
            <div className="sc-warning" role="note">
              Custom functions and script buttons of this workbook are off until you enable them.{' '}
              <button type="button" onClick={() => controller.enableScripts(unitId)}>Enable scripts</button>
            </div>
          )}
          <label className="sc-field">
            Time limit (seconds)
            <input type="number" min={1} max={3600} value={state.timeoutSeconds ?? DEFAULT_TIMEOUT_SECONDS} onChange={(e) => controller.setTimeoutSeconds(Number(e.target.value))} disabled={!unitId} />
          </label>
        </nav>
        <div className="sc-main">
          {selected ? (
            <ScriptEditor key="script" controller={controller} scriptId={selected.id} source={selected.source} scheme={scheme} onRun={run} handle={editorRef} />
          ) : module ? (
            <VbaViewer module={module} scheme={scheme} />
          ) : (
            <div className="sc-placeholder">Select a script, or choose New.</div>
          )}
          <Output controller={controller} />
        </div>
      </div>
    </aside>
  )
}

function ScriptEditor({ controller, scriptId, source, scheme, onRun, handle }: { controller: ScriptsController; scriptId: string; source: string; scheme: 'light' | 'dark'; onRun(): void; handle: { current: { flush(): void } | null } }) {
  const host = useRef<HTMLDivElement>(null)
  const editor = useRef<ReturnType<typeof monaco.editor.create> | null>(null)
  const pending = useRef<{ id: string; timer: ReturnType<typeof setTimeout> } | null>(null)
  const runRef = useRef(onRun)
  runRef.current = onRun

  const flush = useCallback(() => {
    const p = pending.current
    if (!p) return
    clearTimeout(p.timer)
    pending.current = null
    const model = monaco.editor.getModel(modelUri(p.id))
    if (model) controller.setSource(p.id, model.getValue())
  }, [controller])
  handle.current = { flush }

  useEffect(() => {
    setupMonaco()
    if (!host.current) return
    const instance = monaco.editor.create(host.current, {
      automaticLayout: true,
      minimap: { enabled: false },
      fontSize: 13,
      tabSize: 2,
      scrollBeyondLastLine: false,
      theme: monacoTheme(resolvedColorScheme()),
      fixedOverflowWidgets: true,
    })
    instance.addCommand(monaco.KeyMod.CtrlCmd | monaco.KeyCode.Enter, () => runRef.current())
    const change = instance.onDidChangeModelContent(() => {
      const model = instance.getModel()
      if (!model) return
      const id = model.uri.path.replace(/^\/scripts\//, '').replace(/\.js$/, '')
      if (pending.current && pending.current.id !== id) flush()
      if (pending.current) clearTimeout(pending.current.timer)
      pending.current = { id, timer: setTimeout(flush, SAVE_DELAY_MS) }
      monaco.editor.setModelMarkers(model, 'run', [])
    })
    const blur = instance.onDidBlurEditorText(flush)
    editor.current = instance
    return () => {
      flush()
      change.dispose()
      blur.dispose()
      instance.getModel()?.dispose()
      instance.dispose()
      editor.current = null
    }
  }, [flush])

  // The script shown, and its text when it changed outside the editor (undo, a recording).
  // One model at a time: scripts are separate programs, and the JavaScript service would see
  // two open models as one global scope (a "main" in each would clash).
  useEffect(() => {
    const instance = editor.current
    if (!instance) return
    const uri = modelUri(scriptId)
    const current = instance.getModel()
    if (current && current.uri.toString() !== uri.toString()) {
      flush()
      current.dispose()
    }
    let model = monaco.editor.getModel(uri)
    if (!model) model = monaco.editor.createModel(source, 'javascript', uri)
    else if (model.getValue() !== source && pending.current?.id !== scriptId) model.setValue(source)
    if (instance.getModel() !== model) instance.setModel(model)
  }, [scriptId, source, flush])

  useEffect(() => monaco.editor.setTheme(monacoTheme(scheme)), [scheme])

  // An error from the last run: a squiggle at its line.
  const outcome = controller.lastOutcome
  useEffect(() => {
    const model = monaco.editor.getModel(modelUri(scriptId))
    if (!model || !outcome || outcome.ok || !outcome.error.line || controller.find(scriptId)?.name !== outcome.script) return
    const line = Math.min(outcome.error.line, model.getLineCount())
    monaco.editor.setModelMarkers(model, 'run', [{
      severity: monaco.MarkerSeverity.Error,
      message: outcome.error.message,
      startLineNumber: line,
      endLineNumber: line,
      startColumn: outcome.error.column ?? 1,
      endColumn: model.getLineMaxColumn(line),
    }])
    editor.current?.revealLineInCenterIfOutsideViewport(line)
  }, [outcome, scriptId, controller])

  return <div className="sc-editor" ref={host} />
}

function VbaViewer({ module, scheme }: { module: VbaModule; scheme: 'light' | 'dark' }) {
  const host = useRef<HTMLDivElement>(null)
  // As the VB editor shows it: the Attribute header lines are hidden.
  const text = useMemo(() => visibleSource(module.source), [module])
  useEffect(() => {
    setupMonaco()
    if (!host.current) return
    const model = monaco.editor.createModel(text, 'vb')
    const instance = monaco.editor.create(host.current, { model, readOnly: true, automaticLayout: true, minimap: { enabled: false }, fontSize: 13, scrollBeyondLastLine: false, theme: monacoTheme(resolvedColorScheme()), domReadOnly: true })
    return () => {
      instance.dispose()
      model.dispose()
    }
  }, [text])
  useEffect(() => monaco.editor.setTheme(monacoTheme(scheme)), [scheme])
  return (
    <>
      <div className="sc-banner" role="note">VBA module “{module.name}” from the Excel file. Read-only: VBA never runs in this app. Export as .xlsm to keep it.</div>
      <div className="sc-editor" ref={host} />
    </>
  )
}

function Output({ controller }: { controller: ScriptsController }) {
  const list = useRef<HTMLDivElement>(null)
  const lines = controller.output
  useEffect(() => {
    const el = list.current
    if (el) el.scrollTop = el.scrollHeight
  }, [lines.length, controller.getVersion()])
  return (
    <section className="sc-output" aria-label="Output">
      <div className="sc-output__bar">
        <span>Output</span>
        <span className="sc-spacer" />
        <button type="button" onClick={() => controller.clearOutput()}>Clear</button>
      </div>
      <div className="sc-output__lines" ref={list} role="log" aria-live="polite">
        {lines.map((line, i) => (
          <div key={i} className={`sc-line sc-line--${line.level}`}>{line.text}</div>
        ))}
      </div>
    </section>
  )
}

function modelUri(id: string) {
  return monaco.Uri.parse(`file:///scripts/${id}.js`)
}
