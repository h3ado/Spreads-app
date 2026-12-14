/**
 * A plugin's panel, drawn by the app from the checked description (src/plugins/panel-schema.ts).
 * Everything the plugin supplied is shown as text through React (never as HTML); ids are
 * prefixed so they cannot collide with the app's own. Clicks and changes are sent to the
 * plugin as events with the current values of every field.
 */
import { useEffect, useId, useRef, useState } from 'react'
import type { OpenPanel, PluginManager } from '../manager'
import { initialValues, type PanelNode } from '../panel-schema'

type Values = Record<string, string | number | null>

export function PanelView({ manager, panel }: { manager: PluginManager; panel: OpenPanel }) {
  const id = useId()
  const [values, setValues] = useState<Values>({})
  const ui = panel.ui
  // A new description from the plugin resets the fields to its values.
  useEffect(() => {
    if (ui) setValues(initialValues(ui))
  }, [ui])
  const send = (type: 'click' | 'change', target: string, value?: string | number | null, override?: Values) => {
    void manager.panelEvent({ type, id: target, ...(value === undefined ? {} : { value }), values: { ...values, ...override } })
  }
  return (
    <aside className="pl-panel" aria-labelledby={`${id}-title`} data-plugin-panel={`${panel.key}/${panel.panelId}`} aria-busy={panel.busy}>
      <div className="pl-panel__head">
        <div>
          <h2 id={`${id}-title`}>{panel.title}</h2>
          <p className="pl-meta">Plugin: {panel.pluginName}</p>
        </div>
        <button type="button" className="pl-close" aria-label={`Close ${panel.title}`} onClick={() => manager.closePanel()}>✕</button>
      </div>
      <div className="pl-panel__body">
        {panel.error && <p className="pl-error" role="alert">{panel.error}</p>}
        {!ui && !panel.error && <p className="pl-note">{panel.busy ? 'Loading…' : 'This panel has nothing to show yet.'}</p>}
        {ui && <Nodes nodes={ui.body} prefix={id} values={values} setValue={(key, value) => setValues((v) => ({ ...v, [key]: value }))} send={send} />}
      </div>
    </aside>
  )
}

interface NodeProps {
  nodes: PanelNode[]
  prefix: string
  values: Values
  setValue(id: string, value: string | number | null): void
  send(type: 'click' | 'change', id: string, value?: string | number | null, override?: Values): void
}

function Nodes(props: NodeProps) {
  return <>{props.nodes.map((node, i) => <Node key={i} node={node} {...props} />)}</>
}

function Node({ node, prefix, values, setValue, send }: NodeProps & { node: PanelNode }) {
  const fieldId = 'id' in node ? `${prefix}-f-${node.id}` : ''
  switch (node.type) {
    case 'heading': {
      const Tag = node.level === 1 ? 'h3' : node.level === 2 ? 'h4' : 'h5'
      return <Tag className="pl-ui-heading">{node.text}</Tag>
    }
    case 'text':
      return <p className={`pl-ui-text pl-ui-text--${node.tone}`}>{node.text}</p>
    case 'divider':
      return <hr className="pl-ui-divider" />
    case 'button':
      return <button type="button" className={node.variant === 'primary' ? 'pl-primary' : undefined} data-panel-id={node.id} onClick={() => send('click', node.id)}>{node.label}</button>
    case 'input': {
      const value = String(values[node.id] ?? '')
      const commit = () => send('change', node.id, value)
      return (
        <div className="pl-ui-field">
          <label htmlFor={fieldId}>{node.label}</label>
          {node.multiline
            ? <textarea id={fieldId} value={value} placeholder={node.placeholder} rows={4} onChange={(e) => setValue(node.id, e.target.value)} onBlur={commit} />
            : <input id={fieldId} type="text" value={value} placeholder={node.placeholder} onChange={(e) => setValue(node.id, e.target.value)} onBlur={commit} onKeyDown={(e) => { if (e.key === 'Enter') commit() }} />}
        </div>
      )
    }
    case 'number': {
      const value = values[node.id]
      const commit = () => send('change', node.id, typeof value === 'number' ? value : null)
      return (
        <div className="pl-ui-field">
          <label htmlFor={fieldId}>{node.label}</label>
          <input id={fieldId} type="number" value={value ?? ''} min={node.min} max={node.max} step={node.step}
            onChange={(e) => setValue(node.id, e.target.value === '' || !Number.isFinite(e.target.valueAsNumber) ? null : e.target.valueAsNumber)}
            onBlur={commit} onKeyDown={(e) => { if (e.key === 'Enter') commit() }} />
        </div>
      )
    }
    case 'select':
      return (
        <div className="pl-ui-field">
          <label htmlFor={fieldId}>{node.label}</label>
          <select id={fieldId} value={String(values[node.id] ?? node.value)} onChange={(e) => {
            setValue(node.id, e.target.value)
            send('change', node.id, e.target.value, { [node.id]: e.target.value })
          }}>
            {node.options.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
          </select>
        </div>
      )
    case 'table':
      return (
        <div className="pl-ui-table">
          <table>
            {node.caption && <caption>{node.caption}</caption>}
            {node.columns.length > 0 && <thead><tr>{node.columns.map((c, i) => <th key={i} scope="col">{c}</th>)}</tr></thead>}
            <tbody>{node.rows.map((row, r) => <tr key={r}>{row.map((v, c) => <td key={c}>{v === null ? '' : String(v)}</td>)}</tr>)}</tbody>
          </table>
        </div>
      )
    case 'chart':
      return <PanelChart node={node} />
    case 'row':
      return <div className="pl-ui-row"><Nodes nodes={node.children} prefix={prefix} values={values} setValue={setValue} send={send} /></div>
  }
}

/** A simple chart through the app's own chart builder and ECharts (both loaded only when a panel has a chart). */
function PanelChart({ node }: { node: Extract<PanelNode, { type: 'chart' }> }) {
  const ref = useRef<HTMLDivElement>(null)
  const [failed, setFailed] = useState(false)
  useEffect(() => {
    let disposed = false
    let instance: { dispose(): void } | null = null
    void Promise.all([import('../../charts/render/echarts'), import('../../charts/options'), import('../../charts/data'), import('../../charts/model')]).then(([{ echarts }, options, data, model]) => {
      const host = ref.current
      if (disposed || !host) return
      const width = host.clientWidth || 300
      const height = 200
      const spec = model.createSpec({ id: 'plugin-panel-chart', type: node.chartType, source: { sheetId: '', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }, title: node.title ?? null })
      const table = data.buildTable({ values: node.data })
      const chart = echarts.init(host, null, { renderer: 'canvas', width, height })
      // No tooltip: its HTML would carry the plugin's text; the canvas drawing does not.
      chart.setOption({ ...(options.buildOption(spec, table, { width, height }) as object), animation: false, tooltip: { show: false } }, { notMerge: true })
      instance = chart
    }).catch(() => setFailed(true))
    return () => {
      disposed = true
      instance?.dispose()
    }
  }, [node])
  const label = node.title ? `Chart: ${node.title}` : 'Chart'
  return failed ? <p className="pl-error">The chart could not be drawn.</p> : <div ref={ref} className="pl-ui-chart" role="img" aria-label={label} />
}
