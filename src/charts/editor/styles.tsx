/**
 * The "Chart style" section at the top of the editor's Style tab: a gallery of the
 * built-in styles and the user's own ("My styles"), "Follow app theme", and the
 * actions on styles (save, new, edit, rename, duplicate, delete, default, apply to
 * many, export and import). Applying a style is one named undo step.
 */
import { askText } from '../../app/ask-text'
import { lazy, Suspense, useRef, useState, useSyncExternalStore } from 'react'
import type { ChartSpec } from '../model'
import { PALETTES, styleOfSpec } from '../options/common'
import {
  BUILT_IN_STYLES, builtInStyle, type ChartStyleValues, classicWithPalette, cloneValues, isBuiltInId, isHex, type NamedStyle,
} from '../styles/model'
import {
  addUserStyle, chartStylesVersion, duplicateStyle, findStyle, importStyles, loadDefaultStyle, loadUserStyles, onChartStyles, removeUserStyle,
  saveDefaultStyle, StyleFileError, stylesToJson, updateUserStyle,
} from '../styles/store'
import { Checkbox, Section } from './fields'
import type { PanelProps } from './panels'
import { StyleThumb } from './style-thumbs'

// The style editor dialog is its own chunk: most chart edits never open it.
const StyleEditor = lazy(() => import('./StyleEditor'))

interface EditorState {
  mode: 'new' | 'edit'
  /** User style being edited. */
  id?: string
  name: string
  values: ChartStyleValues
}

/** The chart's own style (Classic with its palette when it has none). */
export function ownStyle(spec: ChartSpec) {
  return spec.style ?? classicWithPalette(PALETTES[spec.palette] ?? PALETTES.default)
}

/** What the chart looks like now, as style values: its style plus fills, series colours and legend picked by hand. */
export function currentLook(spec: ChartSpec): ChartStyleValues {
  const values = cloneValues(ownStyle(spec).values)
  if (spec.chartArea.fill && isHex(spec.chartArea.fill)) values.background = spec.chartArea.fill.toLowerCase()
  if (spec.plotArea.fill && isHex(spec.plotArea.fill)) values.plotFill = spec.plotArea.fill.toLowerCase()
  for (const [key, override] of Object.entries(spec.series)) {
    const index = Number(key)
    if (override.color && isHex(override.color) && index < values.palette.length) values.palette[index] = override.color.toLowerCase()
  }
  values.legend = spec.legend.show === false ? 'none' : spec.legend.position === 'left' ? values.legend : spec.legend.position
  return values
}

function download(name: string, text: string): void {
  const blob = new Blob([text], { type: 'application/json' })
  const link = document.createElement('a')
  link.href = URL.createObjectURL(blob)
  link.download = name
  link.click()
  setTimeout(() => URL.revokeObjectURL(link.href), 1000)
}

export function ChartStyleSection({ controller, chart, update }: PanelProps) {
  useSyncExternalStore(onChartStyles, chartStylesVersion)
  const [message, setMessage] = useState<string | null>(null)
  const [editing, setEditing] = useState<EditorState | null>(null)
  const file = useRef<HTMLInputElement>(null)
  const { spec } = chart
  const own = ownStyle(spec)
  const mine = loadUserStyles()
  const named = findStyle(own.id)
  const currentName = named?.name ?? 'Custom'
  const drawn = styleOfSpec(spec)
  const defaults = loadDefaultStyle()
  const isUser = !isBuiltInId(own.id) && mine.some((s) => s.id === own.id)

  const apply = (style: { id: string; values: ChartStyleValues }, name: string, followApp = false) => {
    controller.applyChartStyle([chart.id], style, { followApp, label: `Chart style: ${name}` })
    setMessage(null)
  }

  const saveAs = async () => {
    const name = await askText({ title: 'Save as style', label: 'Style name', initial: spec.title ? `${spec.title} style` : 'My style', okLabel: 'Save' })
    if (name === null) return
    const style = addUserStyle(name, currentLook(spec))
    apply(style, style.name, own.followApp)
    setMessage(`Saved "${style.name}" in My styles.`)
  }

  const applyToMany = (scope: 'sheet' | 'workbook') => {
    const ids = controller.chartIdsIn(scope === 'sheet' ? { sheetId: chart.sheetId } : 'workbook')
    const label = scope === 'sheet' ? `Chart style: ${currentName} (all charts on this sheet)` : `Chart style: ${currentName} (all charts in this workbook)`
    const count = controller.applyChartStyle(ids, own, { followApp: own.followApp, label })
    setMessage(count ? `Applied "${currentName}" to ${count} chart${count === 1 ? '' : 's'}.` : 'Every chart already has this style.')
  }

  const importFile = async (input: HTMLInputElement) => {
    const chosen = input.files?.[0]
    input.value = ''
    if (!chosen) return
    try {
      const { added, skipped } = importStyles(await chosen.text())
      setMessage(`Imported ${added.length} style${added.length === 1 ? '' : 's'}${skipped ? `; ${skipped} left out because they were not valid` : ''}.`)
    } catch (error) {
      setMessage(error instanceof StyleFileError ? error.message : 'That file could not be read.')
    }
  }

  const onSaved = (name: string, values: ChartStyleValues) => {
    if (!editing) return
    if (editing.mode === 'edit' && editing.id) {
      const saved = updateUserStyle(editing.id, { name, values })
      // The chart being edited takes the new look; other charts keep the values they stored.
      if (saved && own.id === saved.id) apply(saved, saved.name, own.followApp)
      setMessage(saved ? `Saved "${saved.name}".` : null)
    } else {
      const style = addUserStyle(name, values)
      apply(style, style.name, own.followApp)
      setMessage(`Saved "${style.name}" in My styles.`)
    }
    setEditing(null)
  }

  const tile = (style: NamedStyle) => {
    const selected = own.id === style.id
    return (
      <button
        key={style.id}
        type="button"
        className={`sc-style${selected ? ' sc-style--selected' : ''}`}
        aria-pressed={selected}
        title={style.name}
        onClick={() => apply(style, style.name, false)}
      >
        <StyleThumb values={style.values} />
        <span className="sc-style__name">{style.name}</span>
      </button>
    )
  }

  return (
    <Section title="Chart style">
      <Checkbox
        label="Follow app theme"
        checked={own.followApp}
        onChange={(followApp) => update((current: ChartSpec) => ({ ...current, style: { ...ownStyle(current), followApp } }))}
      />
      <p className="sc-editor__note">
        {own.followApp ? 'Dark app themes draw this chart in Night, the Terminal theme in Terminal.' : 'Drawn in its own style in every app theme.'}
        {drawn.id !== own.id ? ` Now showing: ${builtInStyle(drawn.id)?.name ?? drawn.id}.` : ''}
      </p>
      <div className="sc-styles" role="group" aria-label="Built-in chart styles">
        {BUILT_IN_STYLES.map(tile)}
      </div>
      <h4 className="sc-editor__subheading">My styles</h4>
      {mine.length
        ? <div className="sc-styles" role="group" aria-label="My chart styles">{mine.map(tile)}</div>
        : <p className="sc-editor__note">Styles you save or import appear here.</p>}

      <p className="sc-editor__note sc-style-current">
        This chart: <strong>{currentName}</strong>{defaults.styleId === own.id ? ' (default for new charts)' : ''}
      </p>
      <div className="sc-row sc-row--wrap">
        <button type="button" className="sc-button" onClick={saveAs}>Save as style…</button>
        {isUser
          ? <button type="button" className="sc-button" onClick={() => setEditing({ mode: 'edit', id: own.id, name: currentName, values: cloneValues(own.values) })}>Edit style…</button>
          : <button type="button" className="sc-button" onClick={() => setEditing({ mode: 'new', name: `${currentName} copy`, values: cloneValues(own.values) })}>New style…</button>}
      </div>
      {isUser && (
        <div className="sc-row sc-row--wrap">
          <button
            type="button"
            className="sc-button"
            onClick={async () => {
              const name = await askText({ title: 'Rename style', label: 'Style name', initial: currentName, okLabel: 'Rename' })
              if (name === null) return
              const saved = updateUserStyle(own.id, { name })
              setMessage(saved ? `Renamed to "${saved.name}".` : null)
            }}
          >
            Rename…
          </button>
          <button type="button" className="sc-button" onClick={() => setMessage(`Saved "${duplicateStyle({ id: own.id, name: currentName, values: own.values }).name}".`)}>Duplicate</button>
          <button
            type="button"
            className="sc-button sc-button--danger"
            onClick={() => {
              if (!window.confirm(`Delete the style "${currentName}"? Charts that use it keep their look.`)) return
              removeUserStyle(own.id)
              setMessage(`Deleted "${currentName}".`)
            }}
          >
            Delete style
          </button>
        </div>
      )}
      <div className="sc-row sc-row--wrap">
        <button
          type="button"
          className="sc-button"
          aria-pressed={defaults.styleId === own.id}
          disabled={!named}
          onClick={() => {
            saveDefaultStyle({ styleId: own.id, followApp: own.followApp })
            setMessage(`New charts will use "${currentName}".`)
          }}
        >
          Use for new charts
        </button>
      </div>
      <div className="sc-row sc-row--wrap">
        <button type="button" className="sc-button" onClick={() => applyToMany('sheet')}>Apply to all charts on this sheet</button>
        <button type="button" className="sc-button" onClick={() => applyToMany('workbook')}>Apply to all charts in this workbook</button>
      </div>
      <div className="sc-row sc-row--wrap">
        <button type="button" className="sc-button" disabled={!mine.length} onClick={() => download('chart-styles.json', stylesToJson(mine))}>Export my styles…</button>
        <button type="button" className="sc-button" onClick={() => file.current?.click()}>Import styles…</button>
      </div>
      <input ref={file} type="file" accept="application/json,.json" hidden aria-hidden="true" tabIndex={-1} onChange={(event) => void importFile(event.currentTarget)} />
      {message && <p className="sc-editor__note" role="status">{message}</p>}
      {editing && (
        <Suspense fallback={null}>
          <StyleEditor
            dark={controller.getAppliedTheme() === 'dark'}
            title={editing.mode === 'edit' ? 'Edit chart style' : 'New chart style'}
            initialName={editing.name}
            initialValues={editing.values}
            onCancel={() => setEditing(null)}
            onSave={onSaved}
          />
        </Suspense>
      )}
    </Section>
  )
}
