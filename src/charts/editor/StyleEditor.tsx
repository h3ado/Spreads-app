/**
 * The chart style editor: a small dialog over the app for one of the user's styles.
 * Colour swatches use the browser's colour input; palette colours can be changed,
 * added and removed (6 to 10); the preview redraws as fields change. Nothing is
 * stored until Save.
 */
import { type KeyboardEvent, useEffect, useId, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import {
  CHART_FONTS, type ChartFont, type ChartStyleValues, cloneValues, FONT_KEYS, type GridStyle, LIMITS, PALETTE_MAX, PALETTE_MIN,
  type StyleLegend,
} from '../styles/model'
import { Checkbox, ColorField, NumberField, Select, Slider, TextField } from './fields'
import { StylePreview } from './style-thumbs'
import './editor.css'

export interface StyleEditorProps {
  title: string
  initialName: string
  initialValues: ChartStyleValues
  dark: boolean
  onSave(name: string, values: ChartStyleValues): void
  onCancel(): void
}

const COLOR_FIELDS: Array<[keyof ChartStyleValues, string]> = [
  ['background', 'Background'],
  ['text', 'Text'],
  ['title', 'Title'],
  ['gridColor', 'Gridlines'],
  ['up', 'Up (rises)'],
  ['down', 'Down (falls)'],
]

export default function StyleEditor({ title, initialName, initialValues, dark, onSave, onCancel }: StyleEditorProps) {
  const [name, setName] = useState(initialName)
  const [values, setValues] = useState<ChartStyleValues>(() => cloneValues(initialValues))
  const [error, setError] = useState<string | null>(null)
  const panel = useRef<HTMLDivElement>(null)
  const titleId = useId()
  const set = (change: Partial<ChartStyleValues>) => setValues((current) => ({ ...current, ...change }))
  const setColor = (index: number, color: string) => setValues((current) => ({ ...current, palette: current.palette.map((c, i) => (i === index ? color.toLowerCase() : c)) }))

  // Focus goes into the dialog and back to what opened it afterwards.
  useEffect(() => {
    const opener = document.activeElement as HTMLElement | null
    panel.current?.querySelector<HTMLElement>('input, button, select')?.focus()
    return () => opener?.focus?.()
  }, [])

  // Escape closes the dialog first, before the sidebar or the grid see it (they listen on the window too).
  const cancel = useRef(onCancel)
  cancel.current = onCancel
  useEffect(() => {
    const onEscape = (event: globalThis.KeyboardEvent) => {
      if (event.key !== 'Escape') return
      event.preventDefault()
      event.stopImmediatePropagation()
      cancel.current()
    }
    window.addEventListener('keydown', onEscape, true)
    return () => window.removeEventListener('keydown', onEscape, true)
  }, [])

  const save = () => {
    const clean = name.trim()
    if (!clean) {
      setError('Give the style a name.')
      return
    }
    onSave(clean, values)
  }

  const onKeyDown = (event: KeyboardEvent) => {
    // Keys typed here never reach the grid.
    event.stopPropagation()
    if (event.key !== 'Tab') return
    // Keep Tab inside the dialog.
    const items = [...(panel.current?.querySelectorAll<HTMLElement>('input:not([disabled]):not([hidden]), button:not([disabled]), select') ?? [])]
    if (!items.length) return
    const first = items[0]
    const last = items[items.length - 1]
    if (event.shiftKey && document.activeElement === first) {
      event.preventDefault()
      last.focus()
    } else if (!event.shiftKey && document.activeElement === last) {
      event.preventDefault()
      first.focus()
    }
  }

  return createPortal(
    <div className="sc-style-dialog" onPointerDown={(event) => event.stopPropagation()}>
      <div className="sc-style-dialog__backdrop" onClick={onCancel} />
      <div
        ref={panel}
        className={`sc-editor sc-style-dialog__panel${dark ? ' sc-editor--dark' : ''}`}
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        onKeyDown={onKeyDown}
      >
        <h2 id={titleId} className="sc-style-dialog__title">{title}</h2>
        <div className="sc-style-dialog__body">
          <div className="sc-style-dialog__fields">
            <TextField label="Name" value={name} onCommit={(text) => { setName(text); setError(null) }} error={error} />

            <fieldset className="sc-fieldset">
              <legend>Palette ({values.palette.length} colours)</legend>
              <ol className="sc-style-palette">
                {values.palette.map((color, i) => (
                  <li key={i}>
                    <ColorField label={`Palette colour ${i + 1}`} value={color} onCommit={(next) => setColor(i, next)} />
                    <button
                      type="button"
                      className="sc-icon-button"
                      aria-label={`Remove palette colour ${i + 1}`}
                      title="Remove"
                      disabled={values.palette.length <= PALETTE_MIN}
                      onClick={() => set({ palette: values.palette.filter((_, k) => k !== i) })}
                    >
                      ×
                    </button>
                  </li>
                ))}
              </ol>
              <button
                type="button"
                className="sc-button"
                disabled={values.palette.length >= PALETTE_MAX}
                onClick={() => set({ palette: [...values.palette, values.palette[values.palette.length % PALETTE_MIN]] })}
              >
                Add colour
              </button>
            </fieldset>

            <fieldset className="sc-fieldset">
              <legend>Colours</legend>
              <div className="sc-style-colors">
                {COLOR_FIELDS.map(([key, label]) => (
                  <div key={key} className="sc-row sc-row--center">
                    <ColorField label={label} value={values[key] as string} onCommit={(color) => set({ [key]: color.toLowerCase() })} />
                    <span>{label}</span>
                  </div>
                ))}
                <div className="sc-row sc-row--center">
                  <ColorField label="Plot area" value={values.plotFill ?? values.background} onCommit={(color) => set({ plotFill: color.toLowerCase() })} />
                  <span>Plot area</span>
                  {values.plotFill && <button type="button" className="sc-link" onClick={() => set({ plotFill: null })}>Same as background</button>}
                </div>
              </div>
            </fieldset>

            <fieldset className="sc-fieldset">
              <legend>Text</legend>
              <Select<ChartFont> label="Font" value={values.font} options={FONT_KEYS.map((key) => ({ value: key, label: CHART_FONTS[key].label }))} onChange={(font) => set({ font })} />
              <NumberField label="Title size" value={values.titleSize} min={LIMITS.titleSize[0]} max={LIMITS.titleSize[1]} onCommit={(size) => set({ titleSize: size ?? 14 })} />
              <Checkbox label="Bold title" checked={values.titleWeight === 'bold'} onChange={(on) => set({ titleWeight: on ? 'bold' : 'normal' })} />
              <NumberField label="Axis label size" value={values.axisLabelSize} min={LIMITS.axisLabelSize[0]} max={LIMITS.axisLabelSize[1]} onCommit={(size) => set({ axisLabelSize: size ?? 11 })} />
            </fieldset>

            <fieldset className="sc-fieldset">
              <legend>Lines and gridlines</legend>
              <Select<GridStyle> label="Gridlines" value={values.gridStyle} options={[{ value: 'solid', label: 'Solid' }, { value: 'dashed', label: 'Dashed' }, { value: 'none', label: 'None' }]} onChange={(gridStyle) => set({ gridStyle })} />
              <Checkbox label="Axis line" checked={values.axisLine} onChange={(axisLine) => set({ axisLine })} />
              <Slider label="Line width" value={values.lineWidth} min={LIMITS.lineWidth[0]} max={LIMITS.lineWidth[1]} step={0.5} suffix=" px" onChange={(lineWidth) => set({ lineWidth })} />
              <Checkbox label="Markers on lines" checked={values.markers} onChange={(markers) => set({ markers })} />
            </fieldset>

            <fieldset className="sc-fieldset">
              <legend>Bars and legend</legend>
              <Slider label="Bar corner radius" value={values.barRadius} min={LIMITS.barRadius[0]} max={LIMITS.barRadius[1]} suffix=" px" onChange={(barRadius) => set({ barRadius })} />
              <Select<StyleLegend> label="Legend" value={values.legend} options={[{ value: 'top', label: 'Top' }, { value: 'bottom', label: 'Bottom' }, { value: 'right', label: 'Right' }, { value: 'none', label: 'None' }]} onChange={(legend) => set({ legend })} />
              <Checkbox label="Border around the chart" checked={values.border} onChange={(border) => set({ border })} />
            </fieldset>
          </div>
          <div className="sc-style-dialog__preview">
            <StylePreview values={values} name={name} />
          </div>
        </div>
        <div className="sc-style-dialog__foot">
          <button type="button" className="sc-button" onClick={onCancel}>Cancel</button>
          <button type="button" className="sc-button sc-button--primary" onClick={save}>Save style</button>
        </div>
      </div>
    </div>,
    document.body,
  )
}
