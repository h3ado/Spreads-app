import { Fragment, type ReactNode, useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { ACTIONS } from '../actions'
import { TaskForm, TaskView } from '../agent/ui/TaskView'
import { getAssistant, OPEN_FORMULA_BOX_EVENT } from '../current'
import { DESKTOP_SETTINGS, isDesktop } from '../../app/files'
import { SettingsButton } from '../../app/SettingsButton'
import type { Item, Proposal } from '../loop'
import { type Block, type Inline, parseMarkdown } from '../markdown'
import type { Effort } from '../request'
import type { AssistantController } from '../runtime'
import { formatUsage } from '../usage'
import { AuditView } from '../agent/ui/AuditView'
import { controllerLinks, LinkedText, RefButton, type RefLinks } from './links'
import './panel.css'

const QUICK_ACTIONS: Array<[label: string, prompt: string]> = [
  ['Explain this formula', 'Explain the formula in the selected cell: what it calculates, step by step, and anything that looks wrong.'],
  ['Find errors in this sheet', 'Check this sheet for errors: formula errors, broken references, inconsistent formulas in a row or column, and hard-coded numbers where a formula is expected. List what you find; do not change anything yet.'],
  ['Build a chart of the selection', 'Build a suitable chart of the selected data.'],
  ['Summarise this table', 'Summarise the table around the selection: what it contains, totals and notable patterns.'],
  ['Clean this data', 'Look at the selected data and propose clean-up: trim spaces, fix inconsistent capitalisation and number formats, and flag duplicates or blanks.'],
]

// ---------------------------------------------------------------- markdown (React elements only, never HTML)

function InlineView({ nodes, links }: { nodes: Inline[]; links: RefLinks | null }) {
  return (
    <>
      {nodes.map((node, i) => {
        switch (node.type) {
          case 'text': return <LinkedText key={i} text={node.text} links={links} />
          case 'strong': return <strong key={i}><InlineView nodes={node.children} links={links} /></strong>
          case 'em': return <em key={i}><InlineView nodes={node.children} links={links} /></em>
          case 'code': {
            const target = links?.index.size ? links.index.resolve(node.text) : null
            return target && links ? <RefButton key={i} text={node.text} target={target} links={links} code /> : <code key={i}>{node.text}</code>
          }
          case 'link': return <a key={i} href={node.href} target="_blank" rel="noopener noreferrer"><InlineView nodes={node.children} links={null} /></a>
        }
      })}
    </>
  )
}

export function Markdown({ text, links = null }: { text: string; links?: RefLinks | null }) {
  const blocks: Block[] = parseMarkdown(text)
  return (
    <div className="ai-md">
      {blocks.map((block, i) => {
        switch (block.type) {
          case 'paragraph': return <p key={i}><InlineView nodes={block.children} links={links} /></p>
          case 'heading': return <p key={i} className="ai-md__heading"><InlineView nodes={block.children} links={links} /></p>
          case 'code': return <pre key={i}><code>{block.text}</code></pre>
          case 'list': {
            const items = block.items.map((item, j) => <li key={j}><InlineView nodes={item} links={links} /></li>)
            return block.ordered ? <ol key={i}>{items}</ol> : <ul key={i}>{items}</ul>
          }
          case 'table': return (
            <table key={i}>
              <thead><tr>{block.header.map((cell, j) => <th key={j}><InlineView nodes={cell} links={links} /></th>)}</tr></thead>
              <tbody>{block.rows.map((row, r) => <tr key={r}>{row.map((cell, j) => <td key={j}><InlineView nodes={cell} links={links} /></td>)}</tr>)}</tbody>
            </table>
          )
        }
      })}
    </div>
  )
}

// ---------------------------------------------------------------- proposal card

const VALUE_KINDS: Record<string, string> = {
  cell: 'The changed cell',
  spill: 'Part of the area the result spills into',
  dependent: 'A cell that depends on the changed cell',
  cleared: 'Emptied by the change',
}

function ProposalCard({ controller, proposal }: { controller: AssistantController; proposal: Proposal }) {
  const [checked, setChecked] = useState<Set<string>>(() => new Set(proposal.changes.map((c) => c.id)))
  const [note, setNote] = useState('')
  const [open, setOpen] = useState<Set<string>>(new Set())
  const pending = proposal.status === 'pending'
  const toggle = (set: Set<string>, id: string) => {
    const next = new Set(set)
    if (next.has(id)) next.delete(id)
    else next.add(id)
    return next
  }
  const statusText: Record<Proposal['status'], string> = {
    pending: 'Waiting for your approval',
    applied: proposal.auto ? 'Applied automatically' : 'Applied',
    partial: 'Partly applied',
    rejected: 'Rejected',
    stopped: 'Stopped, nothing changed',
  }
  return (
    <div className={`ai-proposal ai-proposal--${proposal.status}`}>
      <div className="ai-proposal__head">
        <span>{proposal.changes.length === 1 ? 'Proposed change' : `${proposal.changes.length} proposed changes`}</span>
        <span className="ai-proposal__status">{statusText[proposal.status]}</span>
      </div>
      <ul className="ai-proposal__list">
        {proposal.changes.map((change) => (
          <li key={change.id}>
            <div className="ai-proposal__row">
              {pending && (
                <input type="checkbox" aria-label={`Include: ${change.summary}`} checked={checked.has(change.id)} onChange={() => setChecked((s) => toggle(s, change.id))} />
              )}
              <button type="button" className="ai-link" onClick={() => change.targets[0] && controller.reveal(change.targets[0])} title="Show on the grid">{change.summary}</button>
            </div>
            {proposal.outcome[change.id] && <div className="ai-proposal__outcome">{proposal.outcome[change.id]}</div>}
            {change.values && change.values.length > 0 && (
              <div className="ai-values">
                <table>
                  <thead><tr><th>Cell</th><th>Now</th><th>{pending ? 'After' : 'Expected'}</th></tr></thead>
                  <tbody>
                    {change.values.map((value) => (
                      <tr key={value.address} className={`ai-values__${value.kind}`}>
                        <td title={VALUE_KINDS[value.kind]}>{value.address}</td>
                        <td>{value.before}</td>
                        <td>{value.after}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                <div className="ai-hint">Worked out before applying, without changing the workbook{change.values.some((v) => v.kind === 'dependent') ? '; includes the cells that depend on it' : ''}.</div>
              </div>
            )}
            {change.valuesError && <div className="ai-hint">The result could not be previewed: {change.valuesError}</div>}
            {(change.lines.length > 0 || change.cells) && (
              <button type="button" className="ai-proposal__more" onClick={() => setOpen((s) => toggle(s, change.id))}>
                {open.has(change.id) ? 'Hide details' : 'Details'}
              </button>
            )}
            {open.has(change.id) && (
              <div className="ai-proposal__detail">
                {change.lines.map((line, i) => <div key={i}>{line}</div>)}
                {change.cells && (
                  <table>
                    <thead><tr><th>Cell</th><th>Before</th><th>After</th></tr></thead>
                    <tbody>
                      {change.cells.map((cell) => (
                        <tr key={cell.address}><td>{cell.address}</td><td>{cell.before}</td><td className={cell.after.startsWith('=') ? 'ai-formula' : undefined}>{cell.after}</td></tr>
                      ))}
                    </tbody>
                  </table>
                )}
                {!change.cells && change.tool === 'write_range' && <div>Too many cells to list one by one.</div>}
              </div>
            )}
          </li>
        ))}
      </ul>
      {pending && (
        <div className="ai-proposal__actions">
          <input className="ai-proposal__note" aria-label="Note for Claude if you reject" placeholder="Note for Claude if you reject (optional)" value={note} onChange={(e) => setNote(e.target.value)} />
          <div className="ai-proposal__buttons">
            <button type="button" onClick={() => controller.decide(proposal.id, { approved: [], note: note.trim() || undefined })}>Reject</button>
            {checked.size !== proposal.changes.length && checked.size > 0 && (
              <button type="button" onClick={() => controller.decide(proposal.id, { approved: [...checked], note: note.trim() || undefined })}>Apply selected</button>
            )}
            <button type="button" className="ai-primary" onClick={() => controller.decide(proposal.id, { approved: proposal.changes.map((c) => c.id) })}>Apply all</button>
          </div>
          <div className="ai-hint">Applying is one undo step (Cmd/Ctrl+Z).</div>
        </div>
      )}
    </div>
  )
}

// ---------------------------------------------------------------- conversation

function ItemView({ controller, item }: { controller: AssistantController; item: Item }): ReactNode {
  switch (item.kind) {
    case 'user': return <div className="ai-msg ai-msg--user">{item.text}</div>
    case 'text': return item.text ? <div className="ai-msg ai-msg--assistant"><Markdown text={item.text} links={controllerLinks(controller)} /></div> : null
    case 'thinking': return (
      <details className="ai-thinking">
        <summary>{item.done ? 'Thought' : 'Thinking…'}</summary>
        {item.text ? <div className="ai-thinking__text">{item.text}</div> : <div className="ai-thinking__text">(no summary)</div>}
      </details>
    )
    case 'step': return (
      <div className={`ai-step ai-step--${item.status}`} title={item.detail}>
        <span className="ai-step__dot" />{item.label}{item.status === 'running' ? '…' : ''}{item.status === 'error' && item.detail ? `: ${item.detail}` : ''}
      </div>
    )
    case 'proposal': return <ProposalCard controller={controller} proposal={item.proposal} />
    case 'notice': return <div className={`ai-notice ai-notice--${item.tone}`}>{item.text}</div>
  }
}

function Setup({ controller, error }: { controller: AssistantController; error: boolean }) {
  return (
    <div className="ai-setup">
      <p><strong>Connect Claude to use the assistant.</strong></p>
      {isDesktop ? (
        <>
          <p>{error ? 'The app\'s local server did not answer. Quit and reopen Spreads, then check again.' : 'No Claude credentials are set up yet. Your key is kept in your Mac\'s Keychain and is never entered here.'}</p>
          <ol>
            <li>Open <strong>{DESKTOP_SETTINGS}</strong> (⌘,) and save an API key there,</li>
            <li>or sign in from a terminal: <code>ant auth login</code></li>
            <li>Then check again.</li>
          </ol>
          <SettingsButton label="Open Settings to add a Claude key…" />
        </>
      ) : (
        <>
          <p>{error ? 'The app\'s server did not answer. Start the app with npm run dev (or npm run serve) and try again.' : 'The server has no Claude API credentials yet. Your key stays on the server and is never entered here.'}</p>
          <ol>
            <li>Sign in from a terminal: <code>ant auth login</code></li>
            <li>Or put <code>ANTHROPIC_API_KEY=...</code> in a file named <code>.env.local</code> in the project folder.</li>
            <li>Restart <code>npm run dev</code>, then check again.</li>
          </ol>
        </>
      )}
      <button type="button" onClick={() => void controller.refreshStatus()}>Check again</button>
    </div>
  )
}

function openFormulaBox(): void {
  window.dispatchEvent(new CustomEvent(OPEN_FORMULA_BOX_EVENT))
}

const BUILD_EXAMPLES = [
  'A 5-year SaaS revenue model: starting customers, monthly churn, price per seat, seats per customer, annual price increase',
  'A loan schedule: principal, annual rate, term in years, monthly payments; show total interest',
  'A break-even analysis: fixed costs, price and variable cost per unit; chart profit by volume',
]

function BuildForm({ controller, busy }: { controller: AssistantController; busy: boolean }) {
  const [text, setText] = useState('')
  const ref = useRef<HTMLTextAreaElement>(null)
  useEffect(() => ref.current?.focus(), [])
  const start = () => {
    if (text.trim() && !busy) controller.buildModel(text)
  }
  return (
    <div className="ai-build">
      <div className="ai-build__title">Build a model</div>
      <div className="ai-hint">Describe the model: what it calculates, its inputs and the outputs you want. Claude shows a short plan, then proposes the whole build (inputs in blue, formulas, names, a summary and a chart) for your approval. It is added as new sheets; nothing existing is changed.</div>
      <textarea
        ref={ref}
        aria-label="Describe the model"
        rows={4}
        value={text}
        placeholder={BUILD_EXAMPLES[0]}
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          e.stopPropagation()
          if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) start()
          if (e.key === 'Escape') controller.setBuildForm(false)
        }}
      />
      <div className="ai-build__examples">
        {BUILD_EXAMPLES.map((example) => <button key={example} type="button" className="ai-link" onClick={() => setText(example)}>{example.split(':')[0]}</button>)}
      </div>
      <div className="ai-proposal__buttons">
        <button type="button" onClick={() => controller.setBuildForm(false)}>Cancel</button>
        <button type="button" className="ai-primary" disabled={!text.trim() || busy} onClick={start}>Plan and build</button>
      </div>
    </div>
  )
}

function Chat({ controller, fake }: { controller: AssistantController; fake: boolean }) {
  const session = controller.session
  const state = useSyncExternalStore(session.subscribe, session.getState)
  const [input, setInput] = useState(() => {
    // Prefilled text is used once.
    const draft = controller.draft
    controller.draft = ''
    return draft
  })
  const buildForm = useSyncExternalStore(controller.subscribeUi, controller.getBuildForm)
  const taskForm = useSyncExternalStore(controller.subscribeUi, controller.getTaskForm)
  const task = useSyncExternalStore(controller.task.subscribe, controller.task.getState)
  const audit = useSyncExternalStore(controller.audit.subscribe, controller.audit.getState)
  const auditActive = audit.phase !== 'idle'
  const taskActive = task.phase !== 'idle' || auditActive
  const taskBusy = controller.task.busy || controller.audit.busy
  const [inserting, setInserting] = useState(false)
  const inputRef = useRef<HTMLTextAreaElement>(null)
  const listRef = useRef<HTMLDivElement>(null)
  const lastItem = state.items[state.items.length - 1]
  const lastText = lastItem?.kind === 'text' && lastItem.done ? lastItem.text : null

  useEffect(() => {
    controller.focusInput = () => inputRef.current?.focus()
    return () => {
      controller.focusInput = null
    }
  }, [controller])
  // Text another feature asked to put in the box (Analyse with AI), for the user to edit and send.
  useEffect(() => controller.subscribeUi(() => {
    if (controller.draft) {
      setInput(controller.draft)
      controller.draft = ''
    }
  }), [controller])
  useEffect(() => {
    // The sidebar is the scrolling box (the input sticks to its bottom); keep the newest item in view.
    let box: HTMLElement | null = listRef.current
    while (box && box.scrollHeight <= box.clientHeight + 1) box = box.parentElement
    if (box) box.scrollTop = box.scrollHeight
  }, [state.items])

  const send = (text = input) => {
    if (!text.trim() || state.busy) return
    setInput('')
    void session.send(text.trim())
  }

  return (
    <div className="ai-chat">
      <div className="ai-toolbar">
        <button type="button" onClick={() => controller.newConversation()} disabled={(!state.items.length && !taskActive) || taskBusy}>New conversation</button>
        <label title="How much Claude thinks before answering">
          Effort{' '}
          <select value={state.effort} onChange={(e) => session.setEffort(e.target.value as Effort)}>
            <option value="low">Low</option>
            <option value="medium">Medium</option>
            <option value="high">High</option>
          </select>
        </label>
        <label title="Apply proposed changes without asking. Off by default; lasts for this session only.">
          <input type="checkbox" checked={state.autoApply} onChange={(e) => session.setAutoApply(e.target.checked)} /> Auto-apply
        </label>
      </div>
      {fake && <div className="ai-notice ai-notice--info">Development stand-in (AI_FAKE=1): replies are scripted, not from Claude.</div>}
      <div className="ai-actions" role="group" aria-label="Guided actions">
        <button type="button" className="ai-actions__task" disabled={state.busy || taskBusy} onClick={() => controller.setTaskForm(true)} title="Describe a multi-step job; Claude plans it, you approve the plan, then each step runs with a self-check">Task…</button>
        <button type="button" disabled={state.busy || taskBusy} onClick={() => controller.setBuildForm(true)} title="Describe a model; Claude plans it, then proposes the whole build">Build a model…</button>
        <button type="button" disabled={state.busy || taskBusy} onClick={() => controller.explain()} title="A walkthrough of the inputs, calculations and outputs">Explain workbook</button>
        <button type="button" disabled={state.busy || taskBusy} onClick={() => controller.explain(controller.activeRange())} title="Explain the selected range">Explain selection</button>
        <button type="button" disabled={state.busy || taskBusy} onClick={() => controller.explainNumber()} title="A plain-English walk-through of how the active cell's number is worked out, with links to each cell">Explain this number</button>
        <button type="button" disabled={state.busy || taskBusy} onClick={() => controller.startAudit()} title="Claude runs the app's checks over the whole model, prioritises the findings and proposes fixes for your approval">Audit this model</button>
        <button type="button" disabled={state.busy || taskBusy} onClick={() => void controller.fixError()} title="Fix the error in the active cell (#N/A, #REF!, #DIV/0!, #SPILL!…)">Fix error in cell</button>
        <button type="button" onClick={() => openFormulaBox()} title="Write a formula for the active cell from a description (the fx ✨ box by the formula bar)">Formula from description</button>
      </div>
      {buildForm && <BuildForm controller={controller} busy={state.busy} />}
      {taskForm && <TaskForm controller={controller} busy={state.busy || taskBusy} />}
      {auditActive && <AuditView controller={controller} renderItem={(item) => <ItemView controller={controller} item={item} />} />}
      {task.phase !== 'idle' && !auditActive && <TaskView controller={controller} renderItem={(item) => <ItemView controller={controller} item={item} />} />}
      {!taskActive && state.action && (
        <div className="ai-mode">
          <span><strong>{ACTIONS[state.action].title}</strong> · Claude has only this task&apos;s tools</span>
          <button type="button" className="ai-link" disabled={state.busy} onClick={() => controller.newConversation()}>End</button>
        </div>
      )}
      {!taskActive && <div className="ai-list" ref={listRef}>
        {!state.items.length && (
          <div className="ai-empty">
            Ask about this workbook, or ask Claude to change it. Every change is shown here for your approval before anything in the workbook changes.
          </div>
        )}
        {state.items.map((item) => <ItemView key={item.id} controller={controller} item={item} />)}
        {state.busy && !state.items.some((i) => i.kind === 'proposal' && i.proposal.status === 'pending') && <div className="ai-working">Working…</div>}
        {!state.busy && (state.action === 'explain' || state.action === 'explain-number') && lastText && (
          <div className="ai-after">
            <button type="button" disabled={inserting} onClick={() => {
              setInserting(true)
              void controller.insertNotes(lastText).finally(() => setInserting(false))
            }}>Insert as a note sheet</button>
          </div>
        )}
      </div>}
      {!taskActive && <div className="ai-composer">
        <div className="ai-quick">
          {QUICK_ACTIONS.map(([label, prompt]) => (
            <button key={label} type="button" disabled={state.busy} onClick={() => { setInput(prompt); inputRef.current?.focus() }}>{label}</button>
          ))}
        </div>
        <div className="ai-input">
          <textarea
            ref={inputRef}
            aria-label="Message to Claude"
            value={input}
            placeholder="Ask Claude about this workbook…"
            rows={3}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              // Keep the grid from reacting to keys typed here.
              e.stopPropagation()
              if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) {
                e.preventDefault()
                send()
              }
            }}
          />
          {state.busy
            ? <button type="button" className="ai-stop" onClick={() => session.stop()}>Stop</button>
            : <button type="button" className="ai-primary" disabled={!input.trim()} onClick={() => send()}>Send</button>}
        </div>
        <div className="ai-usage" title="Input, output and cache-read tokens for this conversation, priced at list rates">{formatUsage(state.usage)}</div>
        <div className="ai-hint">The conversation is kept in memory only: it is not saved in the file and is cleared when you open or start another workbook.</div>
      </div>}
    </div>
  )
}

export function AssistantPanel() {
  const controller = getAssistant()
  const status = useSyncExternalStore(controller?.subscribeStatus ?? (() => () => {}), controller?.getStatus ?? (() => 'error' as const))
  if (!controller) return <div className="ai-panel">The assistant is not available.</div>
  return (
    <div className="ai-panel">
      {status === 'loading' && <div className="ai-empty">Checking the connection…</div>}
      {status === 'error' && <Setup controller={controller} error />}
      {status === 'offline' && (
        <div className="ai-setup" role="status">
          <p><strong>You're offline.</strong></p>
          <p>The assistant needs a connection to the app's server. Everything else keeps working; the assistant comes back when you are online again.</p>
          <button type="button" onClick={() => void controller.refreshStatus()}>Check again</button>
        </div>
      )}
      {typeof status === 'object' && !status.configured && <Setup controller={controller} error={false} />}
      {typeof status === 'object' && status.configured && <Chat controller={controller} fake={status.fake} />}
    </div>
  )
}
