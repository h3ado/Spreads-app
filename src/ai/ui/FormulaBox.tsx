/**
 * The fx ✨ box: describe a calculation, get one formula for the active cell with its
 * result previewed (evaluated, not written), then Insert or Cancel. The formula is
 * checked against the engine's functions before it is shown (actions/formula.ts).
 */
import { useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { generateFormula, type FormulaOutcome, insertFormula } from '../actions/formula'
import { getAssistant } from '../current'
import { formatUsage } from '../usage'
import './formula-box.css'

type Phase =
  | { kind: 'idle' }
  | { kind: 'working'; abort: AbortController }
  | { kind: 'done'; outcome: FormulaOutcome }

export function FormulaBox({ onClose }: { onClose: () => void }) {
  const controller = getAssistant()
  const status = useSyncExternalStore(controller?.subscribeStatus ?? (() => () => {}), controller?.getStatus ?? (() => 'error' as const))
  const [target] = useState(() => controller?.activeCell() ?? null)
  const [text, setText] = useState('')
  const [phase, setPhase] = useState<Phase>({ kind: 'idle' })
  const [inserting, setInserting] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const inputRef = useRef<HTMLInputElement>(null)
  useEffect(() => inputRef.current?.focus(), [])
  useEffect(() => () => {
    if (phase.kind === 'working') phase.abort.abort()
  }, [phase])

  if (!controller) return <div className="ai-fx__box">The assistant is not available.</div>
  const configured = typeof status === 'object' && status.configured

  const run = async () => {
    if (!text.trim() || !target || phase.kind === 'working') return
    const abort = new AbortController()
    setError(null)
    setPhase({ kind: 'working', abort })
    const outcome = await generateFormula({ transport: controller.transport, ctx: controller.toolContext(), target, description: text, signal: abort.signal })
    if (!abort.signal.aborted) setPhase({ kind: 'done', outcome })
  }
  const insert = async (formula: string) => {
    if (!target) return
    setInserting(true)
    try {
      await insertFormula(controller.toolContext(), target, formula)
      onClose()
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
      setInserting(false)
    }
  }
  const outcome = phase.kind === 'done' ? phase.outcome : null

  return (
    <div
      className="ai-fx__box"
      role="dialog"
      aria-label="Formula from a description"
      onKeyDown={(e) => {
        e.stopPropagation()
        if (e.key === 'Escape') onClose()
      }}
    >
      <div className="ai-fx__head">
        <span>Formula for <strong>{target ?? 'no cell'}</strong></span>
        <button type="button" className="ai-fx__close" aria-label="Close" onClick={onClose}>×</button>
      </div>
      {!configured && (
        <div className="ai-fx__note">
          {status === 'loading' ? 'Checking the connection…' : status === 'offline' ? 'You\'re offline: the assistant needs a connection to the app\'s server.' : 'Claude is not connected. Open the Assistant panel for the setup steps.'}
        </div>
      )}
      {configured && typeof status === 'object' && status.fake && <div className="ai-fx__note">Development stand-in (AI_FAKE=1): scripted, not Claude.</div>}
      <div className="ai-fx__row">
        <input
          ref={inputRef}
          aria-label="Describe the formula"
          value={text}
          disabled={!configured || !target}
          placeholder="e.g. sum sales for West in Q2"
          onChange={(e) => setText(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !e.nativeEvent.isComposing) {
              e.preventDefault()
              void run()
            }
          }}
        />
        {phase.kind === 'working'
          ? <button type="button" onClick={() => { phase.abort.abort(); setPhase({ kind: 'idle' }) }}>Stop</button>
          : <button type="button" className="ai-fx__primary" disabled={!configured || !text.trim() || !target} onClick={() => void run()}>Write</button>}
      </div>
      {phase.kind === 'working' && <div className="ai-fx__note">Writing a formula…</div>}
      {outcome && !outcome.ok && <div className="ai-fx__error">{outcome.message}</div>}
      {outcome && outcome.ok && (
        <div className="ai-fx__result">
          <code className="ai-fx__formula">{outcome.formula}</code>
          <div className={`ai-fx__preview${outcome.preview.kind === 'error' ? ' ai-fx__preview--error' : ''}`}>
            Result: <strong>{outcome.preview.value === '' ? '(empty)' : outcome.preview.value}</strong>
            {outcome.preview.kind === 'array' && <span> (spills {outcome.preview.rows}×{outcome.preview.columns}: {outcome.preview.items!.slice(0, 6).join(', ')}{outcome.preview.items!.length > 6 ? '…' : ''})</span>}
          </div>
          {outcome.explanation && <div className="ai-fx__note">{outcome.explanation}</div>}
          {outcome.repairs > 0 && <div className="ai-fx__note">A first attempt used a function this app does not have; it was corrected.</div>}
          <div className="ai-fx__buttons">
            <span className="ai-fx__usage">{formatUsage(outcome.usage)}</span>
            <button type="button" onClick={onClose}>Cancel</button>
            <button type="button" className="ai-fx__primary" disabled={inserting} onClick={() => void insert(outcome.formula)}>Insert</button>
          </div>
        </div>
      )}
      {error && <div className="ai-fx__error">{error}</div>}
      {!outcome && phase.kind === 'idle' && <div className="ai-fx__note">Claude sees the headers and a few rows around the cell, and may use only functions this app calculates. Nothing is written until you press Insert (one undo step).</div>}
    </div>
  )
}
