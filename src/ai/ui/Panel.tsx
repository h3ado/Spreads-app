import { type ReactNode, useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react'
import { ACTIONS, type ActionId } from '../actions'
import { TaskForm, TaskView } from '../agent/ui/TaskView'
import { getAssistant } from '../current'
import { DESKTOP_SETTINGS, isDesktop } from '../../app/files'
import { SettingsButton } from '../../app/SettingsButton'
import { openCustomise } from '../../app/ui-settings'
import { icon } from '../../icons'
import type { Item, Proposal } from '../loop'
import { type Block, type Inline, parseMarkdown } from '../markdown'
import type { AssistantController } from '../runtime'
import { formatUsage } from '../usage'
import { AuditView } from '../agent/ui/AuditView'
import { type ChipTone, Glyph, ScrollX, Spinner, StatusChip, turnStarts, useKitArt, usePinToEnd } from './controls'
import { actionOff, DockTools, FORMULA_OFF, PANEL_ACTIONS } from './DockTools'
import { controllerLinks, LinkedText, RefButton, type RefLinks } from './links'
import './panel.css'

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
          // The panel sits under the sidebar's title, so reply headings start two levels down.
          case 'heading': return <p key={i} className="ai-md__heading" data-level={block.level} role="heading" aria-level={Math.min(6, block.level + 2)}><InlineView nodes={block.children} links={links} /></p>
          case 'code': return <pre key={i} tabIndex={0}><code>{block.text}</code></pre>
          case 'list': {
            const items = block.items.map((item, j) => <li key={j}><InlineView nodes={item} links={links} /></li>)
            return block.ordered ? <ol key={i}>{items}</ol> : <ul key={i}>{items}</ul>
          }
          case 'table': return (
            <ScrollX key={i}>
              <table>
                <thead><tr>{block.header.map((cell, j) => <th key={j}><InlineView nodes={cell} links={links} /></th>)}</tr></thead>
                <tbody>{block.rows.map((row, r) => <tr key={r}>{row.map((cell, j) => <td key={j}><InlineView nodes={cell} links={links} /></td>)}</tr>)}</tbody>
              </table>
            </ScrollX>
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
/** The word shown beside a cell that is not the changed one itself. */
const KIND_WORD: Record<string, string> = { spill: 'spill', dependent: 'depends', cleared: 'cleared' }

const PROPOSAL_TONE: Record<Proposal['status'], ChipTone> = { pending: 'wait', applied: 'ok', partial: 'wait', rejected: 'quiet', stopped: 'quiet' }

function ProposalCard({ controller, proposal }: { controller: AssistantController; proposal: Proposal }) {
  const [checked, setChecked] = useState<Set<string>>(() => new Set(proposal.changes.map((c) => c.id)))
  const [note, setNote] = useState('')
  const [open, setOpen] = useState<Set<string>>(new Set())
  const statusRef = useRef<HTMLSpanElement>(null)
  const decidedHere = useRef(false)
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
  const all = checked.size === proposal.changes.length
  const partial = !all && checked.size > 0
  const decide = (approved: string[], withNote: boolean) => {
    decidedHere.current = true
    controller.decide(proposal.id, withNote ? { approved, note: note.trim() || undefined } : { approved })
  }
  useEffect(() => {
    // The buttons that held focus are gone once the card is decided: keep focus in the card.
    if (pending || !decidedHere.current) return
    decidedHere.current = false
    if (document.activeElement === document.body) statusRef.current?.focus({ preventScroll: true })
  }, [pending])
  return (
    <div className={`ai-card ai-proposal ai-proposal--${proposal.status}`}>
      <div className="ai-proposal__head">
        <span className="ai-card__title">{proposal.changes.length === 1 ? 'Proposed change' : `${proposal.changes.length} proposed changes`}</span>
        <StatusChip ref={statusRef} tabIndex={-1} className="ai-proposal__status" tone={PROPOSAL_TONE[proposal.status]}>{statusText[proposal.status]}</StatusChip>
      </div>
      <ul className="ai-proposal__list">
        {proposal.changes.map((change) => {
          const isOpen = open.has(change.id)
          return (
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
                  <ScrollX>
                    <table>
                      <thead><tr><th>Cell</th><th>Now</th><th>{pending ? 'After' : 'Expected'}</th></tr></thead>
                      <tbody>
                        {change.values.map((value) => (
                          <tr key={value.address} className={`ai-values__${value.kind}`}>
                            <td title={VALUE_KINDS[value.kind]}>{value.address}{KIND_WORD[value.kind] && <span className="ai-values__kind"> · {KIND_WORD[value.kind]}</span>}</td>
                            <td>{value.before}</td>
                            <td>{value.after}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </ScrollX>
                  <div className="ai-hint">Worked out before applying, without changing the workbook{change.values.some((v) => v.kind === 'dependent') ? '; includes the cells that depend on it' : ''}.</div>
                </div>
              )}
              {change.valuesError && <div className="ai-hint ai-proposal__outcome">The result could not be previewed: {change.valuesError}</div>}
              {(change.lines.length > 0 || change.cells) && (
                <button type="button" className="ai-proposal__more" aria-expanded={isOpen} onClick={() => setOpen((s) => toggle(s, change.id))}>
                  <Glyph name="chevron" />{isOpen ? 'Hide details' : 'Details'}
                </button>
              )}
              {isOpen && (
                <div className="ai-proposal__detail" tabIndex={0} role="group" aria-label="Change details">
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
          )
        })}
      </ul>
      {pending && (
        <div className="ai-proposal__actions">
          <input className="ai-proposal__note" aria-label="Note for Claude if you reject" placeholder="Note for Claude if you reject (optional)" value={note} onKeyDown={(e) => e.stopPropagation()} onChange={(e) => setNote(e.target.value)} />
          <div className="ai-hint">Applying is one undo step (Cmd/Ctrl+Z).</div>
          <div className="ai-proposal__buttons">
            <button type="button" onClick={() => decide([], true)}>Reject</button>
            {partial && <button type="button" className="ai-primary" onClick={() => decide([...checked], true)}>Apply selected</button>}
            <button type="button" className={all ? 'ai-primary' : undefined} onClick={() => decide(proposal.changes.map((c) => c.id), false)}>Apply all</button>
          </div>
        </div>
      )}
    </div>
  )
}

// ---------------------------------------------------------------- conversation

function ItemView({ controller, item, first = false }: { controller: AssistantController; item: Item; first?: boolean }): ReactNode {
  const body = itemBody(controller, item)
  if (!first || body === null) return body
  // A Claude turn opens with the mark and the name (decoration: each reply already says "Claude:" to a screen reader).
  return <><div className="ai-who" aria-hidden="true">{icon('ai-assistant-icon', 16)}Claude</div>{body}</>
}

function itemBody(controller: AssistantController, item: Item): ReactNode {
  switch (item.kind) {
    case 'user': return <div className="ai-msg ai-msg--user"><span className="sa-visually-hidden">You: </span>{item.text}</div>
    case 'text': return item.text ? <div className="ai-msg ai-msg--assistant"><span className="sa-visually-hidden">Claude: </span><Markdown text={item.text} links={controllerLinks(controller)} /></div> : null
    case 'thinking': return (
      <details className="ai-thinking">
        <summary>{item.done ? 'Thought' : 'Thinking…'}</summary>
        {item.text ? <div className="ai-thinking__text">{item.text}</div> : <div className="ai-thinking__text">(no summary)</div>}
      </details>
    )
    case 'step': return (
      <div className={`ai-step ai-step--${item.status}`} title={item.detail}>
        <span className="ai-step__mark" aria-hidden="true">{item.status === 'running' ? <Spinner /> : <Glyph name={item.status === 'error' ? 'close' : 'check'} />}</span>
        <span>{item.label}{item.status === 'running' ? '…' : ''}{item.status === 'error' && item.detail ? `: ${item.detail}` : ''}</span>
      </div>
    )
    case 'proposal': return <ProposalCard controller={controller} proposal={item.proposal} />
    case 'notice': return (
      <div className={`ai-notice ai-notice--${item.tone}`}>
        {(item.tone === 'error' || item.tone === 'refusal') && <span className="ai-notice__mark" aria-hidden="true"><Glyph name="alert" /></span>}
        <span>{item.text}</span>
      </div>
    )
  }
}

// ---------------------------------------------------------------- setup

function Setup({ controller, error }: { controller: AssistantController; error: boolean }) {
  return (
    <div className="ai-card ai-setup">
      <span className="ai-setup__icon" aria-hidden="true">{icon('ai-assistant-icon', 32)}</span>
      <p><strong>Connect Claude to use the assistant.</strong></p>
      {isDesktop ? (
        <>
          <p>{error ? 'The app\'s local server did not answer. Quit and reopen Spreads, then check again.' : 'No Claude credentials are set up yet. Your key is kept in your Mac\'s Keychain and is never entered here.'}</p>
          <ol>
            <li>Open <strong>{DESKTOP_SETTINGS}</strong> (⌘,) and save an API key there,</li>
            <li>or sign in from a terminal: <code>ant auth login</code></li>
            <li>Then check again.</li>
          </ol>
          <SettingsButton className="ai-primary" label="Open Settings to add a Claude key…" />
        </>
      ) : (
        <>
          <p>{error ? 'The app\'s server did not answer. Start the app with npm run dev (or npm run serve) and try again.' : 'The server has no Claude API credentials yet. Your key stays on the server and is never shown in this page.'}</p>
          <ol>
            <li>Open <strong>Settings</strong> and save a Claude key under <strong>API keys</strong>,</li>
            <li>or sign in from a terminal: <code>ant auth login</code></li>
            <li>Then check again.</li>
          </ol>
          <button type="button" className="ai-primary" onClick={() => openCustomise()}>Open Settings</button>
        </>
      )}
      <button type="button" onClick={() => void controller.refreshStatus()}>Check again</button>
    </div>
  )
}

// ---------------------------------------------------------------- forms and the empty state

const BUILD_EXAMPLES = [
  'A 5-year SaaS revenue model: starting customers, monthly churn, price per seat, seats per customer, annual price increase',
  'A loan schedule: principal, annual rate, term in years, monthly payments; show total interest',
  'A break-even analysis: fixed costs, price and variable cost per unit; chart profit by volume',
]

function BuildForm({ controller, busy }: { controller: AssistantController; busy: boolean }) {
  const [text, setText] = useState('')
  const ref = useRef<HTMLTextAreaElement>(null)
  useEffect(() => {
    ref.current?.focus({ preventScroll: true })
    ref.current?.closest('.ai-build')?.scrollIntoView({ block: 'nearest' })
  }, [])
  const start = () => {
    if (text.trim() && !busy) controller.buildModel(text)
  }
  return (
    <div className="ai-card ai-build">
      <div className="ai-build__title">{icon('ai-build-model-icon', 16)}Build a model</div>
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

/** The empty conversation: what the assistant does, and the eight guided actions as cards. */
function Start({ controller, busy, autoApply }: { controller: AssistantController; busy: boolean; autoApply: boolean }) {
  return (
    <div className="ai-start">
      <p className="ai-empty">
        Ask about this workbook, or ask Claude to change it.{' '}
        {autoApply ? 'Auto-apply is on: proposed changes are applied without asking.' : 'Every change is shown here for your approval before anything in the workbook changes.'}
      </p>
      <div className="ai-section-title" aria-hidden="true">Start with</div>
      <div className="ai-actions ai-start__grid" role="group" aria-label="Guided actions">
        {PANEL_ACTIONS.map((action) => {
          const off = actionOff(action)
          return (
            <button
              key={action.id}
              type="button"
              className="ai-start__card"
              title={action.description}
              disabled={action.id !== 'formula' && busy}
              aria-disabled={off || undefined}
              onClick={() => !off && action.run(controller)}
            >
              <span className="ai-start__icon" aria-hidden="true">{icon(action.icon, 32)}</span>
              <span className="ai-start__name">{action.label}</span>{' '}
              <span className="ai-start__hint">{off ? FORMULA_OFF : action.hint}</span>
            </button>
          )
        })}
      </div>
      <p className="ai-hint">Kept in memory only; not saved in the file.</p>
    </div>
  )
}

// ---------------------------------------------------------------- chat

const ACTION_ICON: Record<ActionId, string> = {
  'build-model': 'ai-build-model-icon',
  explain: 'ai-explain-workbook-icon',
  'explain-number': 'ai-explain-number-icon',
  'fix-error': 'ai-fix-error-icon',
  'variance-commentary': 'variance-commentary-icon',
}

const isPending = (item: Item) => item.kind === 'proposal' && item.proposal.status === 'pending'

/** What the live region says: the state in a short sentence, never a copy of the conversation's text. */
function announcement(items: Item[], busy: boolean): string {
  const last = items[items.length - 1]
  if (!last) return busy ? 'Claude is working.' : ''
  if (items.some(isPending)) return 'A change is waiting for your approval.'
  if (last.kind === 'notice' && (last.tone === 'error' || last.tone === 'refusal')) return 'There is a problem. See the latest message.'
  if (last.kind === 'proposal') {
    if (last.proposal.status === 'applied') return 'Change applied.'
    if (last.proposal.status === 'rejected') return 'Change rejected.'
    if (last.proposal.status === 'partial') return 'Change partly applied.'
  }
  if (busy) return 'Claude is working.'
  return last.kind === 'text' ? 'Claude replied.' : ''
}

const MAX_INPUT_HEIGHT = 168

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
  const busy = state.busy || taskBusy
  const [inserting, setInserting] = useState(false)
  const inputRef = useRef<HTMLTextAreaElement>(null)
  const listRef = useRef<HTMLDivElement>(null)
  const lastItem = state.items[state.items.length - 1]
  const lastText = lastItem?.kind === 'text' && lastItem.done ? lastItem.text : null
  useKitArt()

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
  // The message box grows with its text, up to a few lines.
  useLayoutEffect(() => {
    const box = inputRef.current
    if (!box) return
    box.style.height = 'auto'
    box.style.height = `${Math.min(box.scrollHeight, MAX_INPUT_HEIGHT)}px`
  }, [input, taskActive])

  const formOpen = buildForm || taskForm
  // A new message from the user, a change that starts waiting and an opening form always come into view.
  const force = `${state.items.filter((i) => i.kind === 'user').length}|${state.items.filter(isPending).map((i) => i.id).join()}|${formOpen}`
  usePinToEnd(listRef, [state.items], force, state.items.length > 0 || formOpen)

  const send = (text = input) => {
    if (!text.trim() || state.busy) return
    setInput('')
    void session.send(text.trim())
  }

  const starts = turnStarts(state.items)
  const render = (item: Item, first: boolean) => <ItemView controller={controller} item={item} first={first} />
  const form = buildForm ? <BuildForm controller={controller} busy={state.busy} /> : taskForm ? <TaskForm controller={controller} busy={busy} /> : null
  const showStart = !state.items.length && !form
  const said = taskActive ? (taskBusy ? 'Claude is working.' : '') : announcement(state.items, state.busy)

  return (
    <div className="ai-chat" data-busy={busy ? 'true' : 'false'}>
      <div className="sa-visually-hidden" role="status" aria-live="polite">{said}</div>
      {fake && <div className="ai-notice ai-notice--info">Development stand-in (AI_FAKE=1): replies are scripted, not from Claude.</div>}
      {taskActive && form}
      {auditActive && <AuditView controller={controller} renderItem={render} actions={<DockTools controller={controller} busy={busy} />} />}
      {task.phase !== 'idle' && !auditActive && <TaskView controller={controller} renderItem={render} actions={<DockTools controller={controller} busy={busy} />} />}
      {!taskActive && (
        <>
          <div className="ai-list" ref={listRef}>
            {showStart && <Start controller={controller} busy={busy} autoApply={state.autoApply} />}
            {state.items.map((item) => <ItemView key={item.id} controller={controller} item={item} first={starts.has(item.id)} />)}
            {state.busy && !state.items.some(isPending) && <div className="ai-working"><Spinner />Working…</div>}
            {!state.busy && (state.action === 'explain' || state.action === 'explain-number') && lastText && (
              <div className="ai-after">
                <button type="button" disabled={inserting} onClick={() => {
                  setInserting(true)
                  void controller.insertNotes(lastText).finally(() => setInserting(false))
                }}>Insert as a note sheet</button>
              </div>
            )}
            {form}
          </div>
          <div className="ai-composer">
            {state.action && (
              <div className="ai-mode">
                <span className="ai-mode__name">{icon(ACTION_ICON[state.action], 16)}<span><strong>{ACTIONS[state.action].title}</strong> · Claude has only this action&apos;s tools</span></span>
                <button type="button" className="ai-link" disabled={state.busy} onClick={() => controller.newConversation()}>End</button>
              </div>
            )}
            <div className="ai-input">
              <textarea
                ref={inputRef}
                aria-label="Message to Claude"
                value={input}
                placeholder="Ask Claude about this workbook…"
                rows={1}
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
              <div className="ai-input__bar">
                <DockTools controller={controller} busy={busy} onPrompt={(text) => { setInput(text); inputRef.current?.focus() }} />
                {state.busy
                  ? <button type="button" className="ai-stop" onClick={() => session.stop()}><Glyph name="stop" />Stop</button>
                  : <button type="button" className="ai-primary ai-send" disabled={!input.trim()} onClick={() => send()}>Send</button>}
              </div>
            </div>
            <div className="ai-usage" title="Input, output and cache-read tokens for this conversation, priced at list rates">{formatUsage(state.usage)}</div>
          </div>
        </>
      )}
    </div>
  )
}

export function AssistantPanel() {
  const controller = getAssistant()
  const status = useSyncExternalStore(controller?.subscribeStatus ?? (() => () => {}), controller?.getStatus ?? (() => 'error' as const))
  if (!controller) return <div className="ai-panel">The assistant is not available.</div>
  return (
    <div className="ai-panel">
      {status === 'loading' && <div className="ai-working"><Spinner />Checking the connection…</div>}
      {status === 'error' && <Setup controller={controller} error />}
      {status === 'offline' && (
        <div className="ai-card ai-setup" role="status">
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
