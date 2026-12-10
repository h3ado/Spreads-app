import { useMemo, useState } from 'react'
import { activeCell } from '../../audit/sheet'
import { ALL_INCLUDES, CATEGORY_TITLES, type NamedStyle, previewCss, type StyleCategory, type StyleIncludes } from '../styles/catalog'
import { THEMES } from '../themes/catalog'
import { Dialog, type DialogProps } from './common'

const ORDER: StyleCategory[] = ['custom', 'good', 'data', 'titles', 'themed', 'number']

export function CellStylesDialog({ services }: DialogProps) {
  const { controller, styles } = services
  const unitId = controller.unitId()
  const [version, setVersion] = useState(0)
  const list = useMemo(() => (unitId ? styles.list(unitId) : []), [unitId, styles, version])
  const close = () => controller.close()
  const pick = (style: NamedStyle) => {
    services.applyStyle(style.name)
    close()
  }
  return (
    <Dialog
      title="Cell Styles"
      onClose={close}
      footer={(
        <>
          <span className="wb-muted" style={{ marginRight: 'auto' }}>Click a style to apply it to the selection.</span>
          <button type="button" onClick={() => controller.open({ kind: 'newCellStyle' })}>New Cell Style…</button>
          <button type="button" onClick={close}>Close</button>
        </>
      )}
    >
      {ORDER.map((category) => {
        const items = list.filter((style) => style.category === category)
        if (!items.length) return null
        return (
          <section key={category}>
            <div className="wb-section-title">{CATEGORY_TITLES[category]}</div>
            <div className="wb-styles">
              {items.map((style) => (
                <div key={style.name} className="wb-style" role="button" tabIndex={0} title={style.name} style={previewCss(style.style)} onClick={() => pick(style)} onKeyDown={(event) => event.key === 'Enter' && pick(style)}>
                  {style.name}
                  {style.category === 'custom' && (
                    <button type="button" className="wb-style__remove" title={`Delete ${style.name}`} onClick={(event) => {
                      event.stopPropagation()
                      if (unitId) styles.remove(unitId, style.name)
                      setVersion((v) => v + 1)
                    }}>✕</button>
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

const INCLUDE_LABELS: Array<[keyof StyleIncludes, string]> = [['number', 'Number'], ['alignment', 'Alignment'], ['font', 'Font'], ['border', 'Border'], ['fill', 'Fill']]

export function NewCellStyleDialog({ services }: DialogProps) {
  const { controller, styles } = services
  const [name, setName] = useState('')
  const [includes, setIncludes] = useState<StyleIncludes>(ALL_INCLUDES)
  const [error, setError] = useState<string | null>(null)
  const close = () => controller.close()
  const create = () => {
    const unitId = controller.unitId()
    const cell = activeCell(controller.engine)
    if (!unitId || !cell) return
    if (!name.trim()) return setError('Type a name for the style.')
    styles.create(unitId, name, cell, includes)
    controller.notify(`Cell style "${name.trim()}" created from the active cell.`, 'success')
    controller.open({ kind: 'cellStyles' })
  }
  return (
    <Dialog title="New Cell Style" onClose={close} footer={<><button type="button" onClick={() => controller.open({ kind: 'cellStyles' })}>Cancel</button><button type="button" className="wb-primary" onClick={create}>OK</button></>}>
      <label className="wb-field">
        Style name
        <input data-autofocus value={name} onChange={(event) => setName(event.target.value)} onKeyDown={(event) => event.key === 'Enter' && create()} />
      </label>
      <div className="wb-muted">The style takes its formatting from the active cell. Style includes:</div>
      <div className="wb-checks">
        {INCLUDE_LABELS.map(([key, label]) => (
          <label key={key} className="wb-row">
            <input type="checkbox" checked={includes[key]} onChange={(event) => setIncludes({ ...includes, [key]: event.target.checked })} />
            {label}
          </label>
        ))}
      </div>
      {error && <div className="wb-error">{error}</div>}
    </Dialog>
  )
}

export function ThemesDialog({ services }: DialogProps) {
  const { controller, themes } = services
  const unitId = controller.unitId()
  const current = unitId ? themes.current(unitId) : null
  const apply = (id: string) => {
    if (!unitId) return
    const count = themes.apply(unitId, id)
    if (count >= 0) controller.notify(count ? `Theme applied; ${count} cell${count === 1 ? '' : 's'} re-coloured.` : 'Theme applied.', 'success')
    controller.close()
  }
  return (
    <Dialog title="Themes" onClose={() => controller.close()}>
      <div className="wb-muted" style={{ marginBottom: 10 }}>
        A theme is a colour set and a pair of fonts. Cells coloured with the current theme’s colours change with it; other colours stay as they are.
        {current?.id === 'file' && ' This workbook uses the theme from its file.'}
      </div>
      <div className="wb-themes">
        {THEMES.map((theme) => (
          <button key={theme.id} type="button" className={`wb-theme${current?.id === theme.id ? ' wb-theme--active' : ''}`} onClick={() => apply(theme.id)} aria-pressed={current?.id === theme.id}>
            <strong>{theme.name}</strong>
            <div className="wb-swatches">{theme.palette.slice(2, 10).map((hex, i) => <span key={i} style={{ background: `#${hex}` }} />)}</div>
            <span className="wb-muted" style={{ fontFamily: theme.majorFont }}>{theme.majorFont} / <span style={{ fontFamily: theme.minorFont }}>{theme.minorFont}</span></span>
          </button>
        ))}
      </div>
    </Dialog>
  )
}
