/**
 * Show changes since…: pick a time (or a saved version), then the changed cells
 * are highlighted on the grid by kind and listed here with who changed them.
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import { columnName } from '../../io/a1'
import { MARK_LABEL, markAddress, type MarkKind } from '../changes'
import type { HistoryController, SincePreset, VersionChoice } from '../controller'
import { when, Who } from './CellHistoryPanel'

const LIST_MAX = 500
const PRESETS: Array<{ id: SincePreset; label: string }> = [
  { id: 'hour', label: 'Last hour' },
  { id: 'opened', label: 'Since I last opened' },
  { id: 'yesterday', label: 'Since yesterday' },
  { id: 'version', label: 'A saved version' },
  { id: 'time', label: 'A specific time' },
]

const localInput = (time: number) => {
  const d = new Date(time - new Date(time).getTimezoneOffset() * 60_000)
  return d.toISOString().slice(0, 16)
}

export function ChangesPanel({ controller }: { controller: HistoryController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const [preset, setPreset] = useState<SincePreset>('hour')
  const [versions, setVersions] = useState<VersionChoice[] | null>(null)
  const [versionId, setVersionId] = useState('')
  const [time, setTime] = useState(() => localInput(Date.now() - 3600_000))
  const open = controller.panel === 'changes'
  const shared = !!controller.shared()
  useEffect(() => {
    if (!open || shared) return
    void controller.versionChoices().then((list) => {
      setVersions(list)
      if (list[0]) setVersionId((current) => current || list[0].id)
    })
  }, [open, shared, controller])
  if (!open) return null
  const state = controller.changes
  const result = state.result
  const opened = controller.presetTime('opened')
  const presets = PRESETS.filter((p) => !(p.id === 'version' && shared))

  const run = () => {
    const label = PRESETS.find((p) => p.id === preset)?.label ?? ''
    if (preset === 'version') {
      const version = versions?.find((v) => v.id === versionId)
      if (version) void controller.showChanges({ versionId, label: `Since the version of ${new Date(version.savedAt).toLocaleString()}` })
      return
    }
    const at = preset === 'time' ? new Date(time).getTime() : controller.presetTime(preset)
    if (at === null || !Number.isFinite(at)) return
    void controller.showChanges({ time: at, label: preset === 'time' ? `Since ${new Date(at).toLocaleString()}` : label })
  }

  const authorOf = (id: string) => state.authors[id] ?? null
  const kinds: MarkKind[] = ['value', 'formula', 'format', 'inserted']
  return (
    <div className="hi-panel" role="complementary" aria-label="Show Changes">
      <div className="hi-head">
        <span>Show Changes</span>
        <button type="button" className="hi-close" onClick={() => { controller.clearChanges(); controller.close() }} aria-label="Close">×</button>
      </div>
      <div className="hi-since">
        <div className="hi-presets" role="radiogroup" aria-label="Since">
          {presets.map((p) => (
            <label key={p.id} className={preset === p.id ? 'hi-preset hi-preset--on' : 'hi-preset'}>
              <input type="radio" name="hi-since" value={p.id} checked={preset === p.id} disabled={p.id === 'opened' && opened === null} onChange={() => setPreset(p.id)} />
              {p.label}
              {p.id === 'opened' && opened !== null ? <span className="hi-muted"> ({when(opened)})</span> : null}
            </label>
          ))}
        </div>
        {preset === 'version' ? (
          <select aria-label="Version" value={versionId} onChange={(event) => setVersionId(event.target.value)}>
            {!versions?.length ? <option value="">No saved versions</option> : null}
            {versions?.map((v) => <option key={v.id} value={v.id}>{new Date(v.savedAt).toLocaleString()} ({v.kind === 'save' ? 'saved' : v.kind === 'auto' ? 'autosaved' : v.kind})</option>)}
          </select>
        ) : null}
        {preset === 'time' ? <input type="datetime-local" aria-label="Time" value={time} onChange={(event) => setTime(event.target.value)} /> : null}
        <div className="hi-since__buttons">
          <button type="button" className="hi-primary" disabled={state.loading} onClick={run}>{state.loading ? 'Comparing…' : 'Show changes'}</button>
          <button type="button" disabled={!state.active} onClick={() => controller.clearChanges()}>Clear highlights</button>
        </div>
      </div>
      {state.error ? <div className="hi-empty hi-error">{state.error}</div> : null}
      {result && state.active ? (
        <>
          <div className="hi-summary">
            <div><strong>{state.label}</strong></div>
            {state.note ? <div className="hi-muted hi-small">{state.note}</div> : null}
            <div className="hi-legend">
              {kinds.map((kind) => (
                <span key={kind} className="hi-legend__item"><span className={`hi-swatch hi-swatch--${kind}`} />{MARK_LABEL[kind]} {kind === 'inserted' ? result.insertedRows.length + result.insertedCols.length : result.counts[kind]}</span>
              ))}
              {result.deletedRows || result.deletedCols ? <span className="hi-muted">{result.deletedRows} row{result.deletedRows === 1 ? '' : 's'} / {result.deletedCols} column{result.deletedCols === 1 ? '' : 's'} deleted</span> : null}
            </div>
            {result.byAuthor.length ? (
              <div className="hi-authors">
                {result.byAuthor.map((a) => <span key={a.id} className="hi-authors__item"><Who author={a.author ?? { id: a.id, name: 'Unknown', color: '#888888' }} /> {a.count}</span>)}
              </div>
            ) : null}
            <div className="hi-muted hi-small">{result.marks.length} cell{result.marks.length === 1 ? '' : 's'} in {result.elapsedMs.toFixed(0)} ms{result.truncated ? ' (some sheets had more changes than listed)' : ''}</div>
          </div>
          <div className="hi-list" role="list">
            {!result.marks.length && !result.insertedRows.length && !result.insertedCols.length && !result.other.length ? <div className="hi-empty">No changes.</div> : null}
            {result.insertedRows.map((line) => (
              <div key={`r${line.sheetId}${line.index}`} role="listitem" className="hi-change" onClick={() => controller.jump(line.sheetId, line.index, 0)}>
                <span className="hi-swatch hi-swatch--inserted" />
                <span className="hi-addr">{result.sheetNames[line.sheetId]}!{line.index + 1}:{line.index + 1}</span>
                <span>Row inserted</span>
                <span>{line.authors.map((id) => <Who key={id} author={authorOf(id)} />)}</span>
              </div>
            ))}
            {result.insertedCols.map((line) => (
              <div key={`c${line.sheetId}${line.index}`} role="listitem" className="hi-change" onClick={() => controller.jump(line.sheetId, 0, line.index)}>
                <span className="hi-swatch hi-swatch--inserted" />
                <span className="hi-addr">{result.sheetNames[line.sheetId]}!{columnName(line.index)}:{columnName(line.index)}</span>
                <span>Column inserted</span>
                <span>{line.authors.map((id) => <Who key={id} author={authorOf(id)} />)}</span>
              </div>
            ))}
            {result.marks.filter((m) => m.kind !== 'inserted').slice(0, LIST_MAX).map((mark) => (
              <div key={`${mark.sheetId}!${mark.row},${mark.col}`} role="listitem" className="hi-change" onClick={() => controller.jump(mark.sheetId, mark.row, mark.col)}>
                <span className={`hi-swatch hi-swatch--${mark.kind}`} title={MARK_LABEL[mark.kind]} />
                <span className="hi-addr">{result.sheetNames[mark.sheetId]}!{markAddress(mark)}</span>
                <span className="hi-change__text"><span className="hi-old">{mark.before || '∅'}</span> → {mark.after || '∅'}</span>
                <span>{mark.authors.slice(0, 2).map((id) => <Who key={id} author={authorOf(id)} />)}{mark.time ? <span className="hi-muted"> {when(mark.time)}</span> : null}</span>
              </div>
            ))}
            {result.marks.length > LIST_MAX ? <div className="hi-empty">…and {result.marks.length - LIST_MAX} more (all highlighted on the grid).</div> : null}
            {result.other.map((text, i) => <div key={`o${i}`} className="hi-change hi-change--other">{text}</div>)}
          </div>
        </>
      ) : null}
    </div>
  )
}
