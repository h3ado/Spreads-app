/**
 * The Branches dialogs: the list (switch, compare, merge, rename, delete), New Branch, Rename,
 * Delete, and the merge dialog with its conflict list. Everything from a workbook is shown as
 * text (React escapes it); nothing here renders HTML from data.
 */
import { useId, useState } from 'react'
import { useEscapeToClose } from '../../app/use-escape'
import type { BranchesController, MergeSession } from '../controller'
import { SHARED_MESSAGE } from '../controller'
import type { Conflict } from '../merge'
import { branchById, branchNameProblem, lineName, MAIN } from '../model'

function Dialog({ title, onClose, children, wide, busy }: { title: string; onClose: () => void; children: React.ReactNode; wide?: boolean; busy?: boolean }) {
  const titleId = useId()
  useEscapeToClose(onClose)
  return (
    <div className="br-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && onClose()}>
      <div className={`br-dialog${wide ? ' br-dialog--wide' : ''}`} role="dialog" aria-modal="true" aria-labelledby={titleId} aria-busy={busy || undefined}>
        <div className="br-head">
          <h2 id={titleId}>{title}</h2>
          <button type="button" className="br-close" aria-label="Close" onClick={onClose}>×</button>
        </div>
        {children}
      </div>
    </div>
  )
}

function Message({ controller }: { controller: BranchesController }) {
  const message = controller.state.message
  return (
    <p className={`br-message${message?.kind === 'error' ? ' br-message--error' : ''}`} role={message?.kind === 'error' ? 'alert' : 'status'}>
      {message?.text ?? ''}
    </p>
  )
}

const when = (time: number | undefined) => (time ? new Date(time).toLocaleString() : '')

export function ManageDialog({ controller }: { controller: BranchesController }) {
  const state = controller.branches()
  const shared = controller.shared()
  const busy = controller.state.busy
  const lines = [MAIN, ...state.branches.map((b) => b.id)]
  return (
    <Dialog title="Branches" onClose={() => controller.close()} busy={busy}>
      <div className="br-body">
        {shared && <p className="br-note">{SHARED_MESSAGE}</p>}
        <p className="br-muted">
          You are on <strong>{lineName(state, state.current)}</strong>. Branches let you try changes on a copy of this workbook and merge them back.
          {' '}Branch history is kept in Version History on this computer{controller.keptLocally() ? '; it was too large (over 20 MB) to save in the .sheet file, so it stays on this computer only' : ' and saved inside the .sheet file'}.
        </p>
        <Message controller={controller} />
        <table className="br-table">
          <caption className="br-sr">Branches of this workbook</caption>
          <thead>
            <tr><th scope="col">Branch</th><th scope="col">Created</th><th scope="col">Status</th><th scope="col"><span className="br-sr">Actions</span></th></tr>
          </thead>
          <tbody>
            {lines.map((line) => {
              const branch = line === MAIN ? null : branchById(state, line)
              const name = lineName(state, line)
              const current = line === state.current
              return (
                <tr key={line} className={current ? 'br-current' : undefined}>
                  <th scope="row">{name}{current && <span className="br-badge">current</span>}</th>
                  <td>{branch ? when(branch.createdAt) : ''}</td>
                  <td>{branch?.mergedAt ? `Merged into ${lineName(state, branch.mergedInto ?? MAIN)} ${when(branch.mergedAt)}` : branch ? `From ${lineName(state, branch.parent ?? MAIN)}` : 'Main line'}</td>
                  <td className="br-actions">
                    {!current && <button type="button" disabled={busy || shared} aria-label={`Switch to ${name}`} onClick={() => void controller.switchTo(line)}>Switch</button>}
                    {!current && <button type="button" disabled={busy} aria-label={`Compare ${name} with ${lineName(state, state.current)}`} onClick={() => void controller.compareWith(line)}>Compare</button>}
                    {!current && <button type="button" disabled={busy || shared} aria-label={`Merge ${name} into ${lineName(state, state.current)}`} onClick={() => void controller.startMerge(line)}>Merge into {lineName(state, state.current)}…</button>}
                    {branch && <button type="button" disabled={busy} aria-label={`Rename ${name}`} onClick={() => controller.open({ kind: 'rename', id: line })}>Rename…</button>}
                    {branch && !current && <button type="button" disabled={busy || shared} aria-label={`Delete ${name}`} onClick={() => controller.open({ kind: 'delete', id: line })}>Delete…</button>}
                  </td>
                </tr>
              )
            })}
          </tbody>
        </table>
      </div>
      <div className="br-foot">
        <button type="button" className="br-primary" disabled={busy || shared} onClick={() => controller.open({ kind: 'new' })}>New Branch…</button>
        <button type="button" onClick={() => controller.close()}>Close</button>
      </div>
    </Dialog>
  )
}

function NameForm({ controller, initial, submitLabel, onSubmit, ignoreId, intro }: { controller: BranchesController; initial: string; submitLabel: string; onSubmit: (name: string) => void; ignoreId?: string; intro: string }) {
  const [name, setName] = useState(initial)
  const inputId = useId()
  const problem = name.trim() ? branchNameProblem(name, controller.branches(), ignoreId) : ''
  return (
    <form
      onSubmit={(event) => {
        event.preventDefault()
        if (!problem && name.trim()) onSubmit(name)
      }}
    >
      <div className="br-body">
        <p className="br-muted">{intro}</p>
        <label className="br-field" htmlFor={inputId}>Branch name</label>
        <input id={inputId} className="br-input" value={name} maxLength={60} autoFocus onChange={(event) => setName(event.target.value)} aria-invalid={!!problem || undefined} aria-describedby={problem ? `${inputId}-problem` : undefined} />
        {problem && <p id={`${inputId}-problem`} className="br-message br-message--error">{problem}</p>}
        <Message controller={controller} />
      </div>
      <div className="br-foot">
        <button type="submit" className="br-primary" disabled={!!problem || !name.trim() || controller.state.busy}>{submitLabel}</button>
        <button type="button" onClick={() => controller.open({ kind: 'manage' })}>Cancel</button>
      </div>
    </form>
  )
}

export function NewBranchDialog({ controller }: { controller: BranchesController }) {
  const state = controller.branches()
  return (
    <Dialog title="New Branch" onClose={() => controller.close()} busy={controller.state.busy}>
      {controller.shared() ? (
        <div className="br-body"><p className="br-note">{SHARED_MESSAGE}</p></div>
      ) : (
        <NameForm
          controller={controller}
          initial=""
          submitLabel="Create Branch"
          intro={`The branch starts from the current state of ${lineName(state, state.current)} (saved as a version first) and becomes the line you are on. Switch back at any time; merge it when you are done.`}
          onSubmit={(name) => void controller.create(name)}
        />
      )}
    </Dialog>
  )
}

export function RenameDialog({ controller, id }: { controller: BranchesController; id: string }) {
  const branch = branchById(controller.branches(), id)
  return (
    <Dialog title="Rename Branch" onClose={() => controller.close()}>
      <NameForm controller={controller} initial={branch?.name ?? ''} submitLabel="Rename" ignoreId={id} intro={`Rename "${branch?.name ?? ''}". Undo puts the old name back.`} onSubmit={(name) => controller.rename(id, name)} />
    </Dialog>
  )
}

export function DeleteDialog({ controller, id }: { controller: BranchesController; id: string }) {
  const branch = branchById(controller.branches(), id)
  return (
    <Dialog title="Delete Branch" onClose={() => controller.close()} busy={controller.state.busy}>
      <div className="br-body">
        <p>Delete the branch <strong>{branch?.name ?? ''}</strong>{branch?.mergedAt ? '' : ' (not merged yet)'}? Its saved versions stay in Version History until they are thinned out; the branch itself can't be brought back.</p>
        <Message controller={controller} />
      </div>
      <div className="br-foot">
        <button type="button" className="br-danger" disabled={controller.state.busy} onClick={() => void controller.remove(id)}>Delete Branch</button>
        <button type="button" onClick={() => controller.open({ kind: 'manage' })}>Cancel</button>
      </div>
    </Dialog>
  )
}

function ConflictItem({ controller, merge, conflict }: { controller: BranchesController; merge: MergeSession; conflict: Conflict }) {
  const resolution = merge.resolutions[conflict.id]
  const [draft, setDraft] = useState(resolution?.pick === 'edit' ? resolution.text : conflict.ours === '(empty)' ? '' : conflict.ours)
  const name = useId()
  const legend = `${conflict.sheet ? `${conflict.sheet} › ` : ''}${conflict.label}`
  return (
    <fieldset className={`br-conflict${resolution ? ' br-conflict--done' : ''}`} data-conflict-id={conflict.id}>
      <legend>{legend}</legend>
      <dl className="br-sides">
        <div><dt>Common version</dt><dd>{conflict.base}</dd></div>
        <div><dt>{merge.targetName} (this line)</dt><dd>{conflict.ours}</dd></div>
        <div><dt>{merge.sourceName} (branch)</dt><dd>{conflict.theirs}</dd></div>
      </dl>
      <div className="br-choices">
        <label><input type="radio" name={name} checked={resolution?.pick === 'ours'} onChange={() => controller.resolve(conflict.id, { pick: 'ours' })} /> Keep {merge.targetName}</label>
        <label><input type="radio" name={name} checked={resolution?.pick === 'theirs'} onChange={() => controller.resolve(conflict.id, { pick: 'theirs' })} /> Take {merge.sourceName}</label>
        {conflict.editable && (
          <>
            <label><input type="radio" name={name} checked={resolution?.pick === 'edit'} onChange={() => controller.resolve(conflict.id, { pick: 'edit', text: draft })} /> Edit value</label>
            <input
              className="br-input br-input--inline"
              aria-label={`Value for ${legend}`}
              value={draft}
              disabled={resolution?.pick !== 'edit'}
              onChange={(event) => {
                setDraft(event.target.value)
                controller.resolve(conflict.id, { pick: 'edit', text: event.target.value })
              }}
            />
          </>
        )}
      </div>
    </fieldset>
  )
}

const SHOWN_CONFLICTS = 300

export function MergeDialog({ controller }: { controller: BranchesController }) {
  const merge = controller.state.merge
  if (!merge) return null
  const { result } = merge
  const busy = controller.state.busy
  const groups = new Map<string, Conflict[]>()
  for (const conflict of result.conflicts.slice(0, SHOWN_CONFLICTS)) {
    const key = conflict.sheet || 'Workbook'
    groups.set(key, [...(groups.get(key) ?? []), conflict])
  }
  const n = result.changes.length
  const m = result.conflicts.length
  return (
    <Dialog title={`Merge ${merge.sourceName} into ${merge.targetName}`} onClose={() => controller.close()} wide busy={busy}>
      <div className="br-body br-body--scroll">
        <p className="br-summary" role="status" data-testid="merge-summary">
          {n} change{n === 1 ? '' : 's'} from {merge.sourceName}, {m} conflict{m === 1 ? '' : 's'}{m ? ` (${result.unresolved} left to resolve)` : ''}.
        </p>
        {result.notes.length > 0 && <ul className="br-notes">{result.notes.map((note, i) => <li key={i}>{note}</li>)}</ul>}
        {n > 0 && (
          <details className="br-changes">
            <summary>Changes taken from {merge.sourceName} ({n})</summary>
            <ul>{result.changes.slice(0, 500).map((change, i) => <li key={i}>{change.sheet ? `${change.sheet}: ` : ''}{change.text}</li>)}</ul>
            {n > 500 && <p className="br-muted">…and {n - 500} more.</p>}
          </details>
        )}
        {m > 0 && (
          <div className="br-conflicts">
            <div className="br-bulk">
              <button type="button" onClick={() => controller.resolveAll('ours')}>Keep all {merge.targetName}</button>
              <button type="button" onClick={() => controller.resolveAll('theirs')}>Take all {merge.sourceName}</button>
            </div>
            {[...groups].map(([sheet, conflicts]) => (
              <section key={sheet} className="br-group" aria-label={`Conflicts on ${sheet}`}>
                <h3>{sheet}</h3>
                {conflicts.map((conflict) => <ConflictItem key={conflict.id} controller={controller} merge={merge} conflict={conflict} />)}
              </section>
            ))}
            {m > SHOWN_CONFLICTS && <p className="br-muted">{m - SHOWN_CONFLICTS} more conflicts are not listed; use Keep all / Take all.</p>}
          </div>
        )}
        {merge.source !== MAIN && (
          <label className="br-check"><input type="checkbox" checked={merge.keep} onChange={(event) => controller.setKeep(event.target.checked)} /> Keep the branch after merging (marked as merged)</label>
        )}
        <Message controller={controller} />
      </div>
      <div className="br-foot">
        <button type="button" className="br-primary" disabled={busy || result.unresolved > 0 || controller.shared()} onClick={() => void controller.apply()}>Apply Merge</button>
        <button type="button" disabled={busy} onClick={() => void controller.preview()}>Preview Changes</button>
        <button type="button" onClick={() => controller.close()}>Cancel</button>
      </div>
    </Dialog>
  )
}
