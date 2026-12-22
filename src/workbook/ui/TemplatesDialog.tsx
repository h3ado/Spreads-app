import type { IStyleData, IWorkbookData } from '@univerjs/presets'
import { useEffect, useState } from 'react'
import { cellContent, type SnapshotCell } from '../diff'
import { type GalleryTemplate, galleryTemplates, openTemplate, removeTemplate, saveTemplate } from '../templates/feature'
import { Dialog, type DialogProps, formatTime } from './common'

const GROUPS: Array<GalleryTemplate['group']> = ['My templates', 'General', 'Personal', 'Business', 'School', 'Calculators', 'Dashboards', 'Finance', 'Investing', 'Accounting']

/** A small picture of the first rows and columns of a template's first sheet. */
function Thumbnail({ template }: { template: GalleryTemplate }) {
  const [data, setData] = useState<Partial<IWorkbookData> | null>(null)
  useEffect(() => {
    let live = true
    void Promise.resolve(template.build()).then((built) => live && setData(built))
    return () => {
      live = false
    }
  }, [template])
  const first = data?.sheetOrder?.[0]
  const sheet = first ? data?.sheets?.[first] : undefined
  const styles = (data?.styles ?? {}) as Record<string, IStyleData>
  return (
    <div className="wb-thumb" aria-hidden="true">
      <table>
        <tbody>
          {Array.from({ length: 11 }, (_, r) => (
            <tr key={r}>
              {Array.from({ length: 7 }, (_, c) => {
                const cell = sheet?.cellData?.[r]?.[c] as (SnapshotCell & { s?: string | IStyleData }) | undefined
                const style = typeof cell?.s === 'string' ? styles[cell.s] : cell?.s
                const content = cellContent(cell)
                const text = content?.value !== null && content?.value !== undefined ? String(content.value) : content?.formula ? '·' : ''
                return <td key={c} style={{ background: style?.bg?.rgb ?? undefined, color: style?.cl?.rgb ?? undefined, fontWeight: style?.bl ? 700 : undefined }}>{text}</td>
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

export function TemplatesDialog({ services }: DialogProps) {
  const { controller } = services
  const [templates, setTemplates] = useState<GalleryTemplate[] | null>(null)
  const refresh = () => void galleryTemplates().then(setTemplates)
  useEffect(refresh, [])
  const open = async (template: GalleryTemplate) => {
    controller.close()
    await openTemplate(template)
  }
  return (
    <Dialog title="New from Template" onClose={() => controller.close()} footer={<><button type="button" style={{ marginRight: 'auto' }} onClick={() => controller.open({ kind: 'saveTemplate' })}>Save current workbook as template…</button><button type="button" onClick={() => controller.close()}>Close</button></>}>
      {!templates && <div className="wb-muted">Loading templates…</div>}
      {GROUPS.map((group) => {
        const items = templates?.filter((t) => t.group === group) ?? []
        if (!items.length) return null
        return (
          <section key={group}>
            <div className="wb-section-title">{group}</div>
            <div className="wb-gallery">
              {items.map((template) => (
                <div key={template.id} className="wb-card" role="button" tabIndex={0} onClick={() => void open(template)} onKeyDown={(event) => event.key === 'Enter' && void open(template)}>
                  <Thumbnail template={template} />
                  <strong>{template.title}</strong>
                  <span className="wb-muted">{template.description || (template.savedAt ? `Saved ${formatTime(template.savedAt)}` : '')}</span>
                  {template.removable && (
                    <button type="button" className="wb-link" style={{ alignSelf: 'flex-start' }} onClick={(event) => {
                      event.stopPropagation()
                      if (window.confirm(`Delete the template “${template.title}” from this browser?`)) void removeTemplate(template).then(refresh)
                    }}>Delete</button>
                  )}
                </div>
              ))}
            </div>
          </section>
        )
      })}
    </Dialog>
  )
}

export function SaveTemplateDialog({ services }: DialogProps) {
  const { controller } = services
  const name = controller.api.getActiveWorkbook()?.getWorkbook().name ?? ''
  const [title, setTitle] = useState(name && name !== 'Untitled' ? name : '')
  const [description, setDescription] = useState('')
  const [error, setError] = useState<string | null>(null)
  const save = async () => {
    const workbook = controller.api.getActiveWorkbook()
    if (!workbook) return
    if (!title.trim()) return setError('Type a name for the template.')
    try {
      await saveTemplate(title, description, workbook.save() as Partial<IWorkbookData>)
      controller.notify(`Saved “${title.trim()}” as a template. It is in New from Template › My templates.`, 'success')
      controller.close()
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
    }
  }
  return (
    <Dialog title="Save as Template" onClose={() => controller.close()} footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="wb-primary" onClick={() => void save()}>Save</button></>}>
      <label className="wb-field">Template name<input data-autofocus value={title} onChange={(event) => setTitle(event.target.value)} /></label>
      <label className="wb-field">Description<textarea rows={3} value={description} onChange={(event) => setDescription(event.target.value)} /></label>
      <div className="wb-muted">The template is kept in this browser (IndexedDB) and appears in New from Template.</div>
      {error && <div className="wb-error">{error}</div>}
    </Dialog>
  )
}

export function CustomViewsDialog({ services }: DialogProps) {
  const { controller, views } = services
  const unitId = controller.unitId()
  const [list, setList] = useState(() => (unitId ? views.list(unitId) : []))
  const [selected, setSelected] = useState<string | null>(list[0]?.guid ?? null)
  const [name, setName] = useState('')
  if (!unitId) return null
  const refresh = () => setList(views.list(unitId))
  const add = () => {
    const view = views.add(name)
    if (!view) return
    setName('')
    refresh()
    setSelected(view.guid)
    controller.notify(`Saved the view “${view.name}”.`, 'success')
  }
  const show = () => {
    if (selected && views.apply(selected)) controller.close()
  }
  return (
    <Dialog title="Custom Views" onClose={() => controller.close()} footer={(
      <>
        <button type="button" disabled={!selected} onClick={() => {
          if (selected) views.remove(unitId, selected)
          refresh()
          setSelected(null)
        }} style={{ marginRight: 'auto' }}>Delete</button>
        <button type="button" onClick={() => controller.close()}>Close</button>
        <button type="button" className="wb-primary" disabled={!selected} onClick={show}>Show</button>
      </>
    )}>
      <div className="wb-list" style={{ minWidth: 'min(440px, 82vw)', marginBottom: 10 }}>
        {!list.length && <div className="wb-list__item wb-muted">No views yet.</div>}
        {list.map((view) => (
          <div key={view.guid} className={`wb-list__item${view.guid === selected ? ' wb-list__item--selected' : ''}`} role="option" aria-selected={view.guid === selected} onClick={() => setSelected(view.guid)} onDoubleClick={() => views.apply(view.guid) && controller.close()} style={{ cursor: 'pointer' }}>
            {view.name}
          </div>
        ))}
      </div>
      <div className="wb-row">
        <input aria-label="Name of a new view" placeholder="Name of a new view" value={name} onChange={(event) => setName(event.target.value)} onKeyDown={(event) => event.key === 'Enter' && add()} className="wb-list__grow" />
        <button type="button" onClick={add} disabled={!name.trim()}>Add</button>
      </div>
      <div className="wb-muted" style={{ marginTop: 8 }}>A view keeps each sheet’s selection, scroll position, zoom, hidden rows and columns, filter and frozen panes.</div>
    </Dialog>
  )
}
