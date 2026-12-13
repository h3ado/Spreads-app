/**
 * The side panel for the selected object: Format Shape (fill, line, shadow,
 * text, rotation), Format Control (Excel's Control tab: linked cell, input
 * range, limits, macro) or the linked picture's source; plus size, z-order
 * and Excel's three "Properties" choices for every object. Every change is one
 * undoable command through the controller.
 */
import { type ReactNode, useEffect, useState, useSyncExternalStore } from 'react'
import type { AnchorType, ObjectsController } from '../controller'
import { getObjectsController } from '../current'
import {
  type ArrowHead, type ControlSpec, CONTROL_LABELS, type Dash, LINE_KINDS, type ObjectSpec, type PictureSpec, SHAPE_KINDS, SHAPE_LABELS, type ShapeKind,
  type ShapeSpec, type ShapeText,
} from '../model'
import { shapeSvg } from '../svg'
import './objects.css'

const noop = () => () => {}
const zero = () => 0

/** A text or number field that commits on Enter or when it loses focus. */
function Field({ value, onCommit, type = 'text', placeholder, step }: { value: string | number; onCommit: (value: string) => void; type?: 'text' | 'number'; placeholder?: string; step?: number }) {
  const [draft, setDraft] = useState(String(value))
  useEffect(() => setDraft(String(value)), [value])
  const commit = () => {
    if (draft !== String(value)) onCommit(draft)
  }
  return (
    <input
      type={type}
      value={draft}
      step={step}
      placeholder={placeholder}
      onChange={(e) => setDraft(e.target.value)}
      onBlur={commit}
      onKeyDown={(e) => {
        if (e.key === 'Enter') commit()
        e.stopPropagation()
      }}
    />
  )
}

// The row's controls are read inside a group named by the label.
const Row = ({ label, children }: { label: string; children: ReactNode }) => (
  <div className="so-row" role="group" aria-label={label}>
    <label>{label}</label>
    {children}
  </div>
)

function Color({ value, onChange, allowNone, noneLabel = 'None' }: { value: string | null; onChange: (value: string | null) => void; allowNone?: boolean; noneLabel?: string }) {
  return (
    <>
      <input type="color" value={value && /^#[0-9a-f]{6}$/i.test(value) ? value : '#000000'} disabled={value === null} onChange={(e) => onChange(e.target.value)} />
      {allowNone && (
        <label>
          <input type="checkbox" checked={value === null} onChange={(e) => onChange(e.target.checked ? null : '#4472c4')} /> {noneLabel}
        </label>
      )}
    </>
  )
}

export function FormatPanel() {
  const controller = getObjectsController()
  useSyncExternalStore(controller?.subscribe ?? noop, controller?.getVersion ?? zero)
  if (!controller) return null
  const ref = controller.find(controller.getSelectedId())
  if (!ref) {
    return (
      <div className="so-panel">
        <p className="so-hint">Select a shape, control or linked picture to format it. Ctrl/Cmd+click or right-click selects a form control.</p>
        <InsertGallery controller={controller} />
      </div>
    )
  }
  const { spec } = ref
  const update = (change: Partial<ObjectSpec>) => controller.update(ref.id, change)
  return (
    <div className="so-panel" onKeyDown={(e) => e.stopPropagation()}>
      <Row label="Name"><Field value={spec.name} onCommit={(name) => name.trim() && update({ name: name.trim() })} /></Row>
      {spec.type === 'shape' && <ShapeSection spec={spec} update={update} />}
      {spec.type === 'control' && <ControlSection spec={spec} update={update} />}
      {spec.type === 'picture' && <PictureSection spec={spec} update={update} />}
      <LayoutSection controller={controller} id={ref.id} />
    </div>
  )
}

function ShapeSection({ spec, update }: { spec: ShapeSpec; update: (change: Partial<ShapeSpec>) => void }) {
  const isLine = LINE_KINDS.has(spec.kind)
  const text: ShapeText | null = spec.text
  const setText = (patch: Partial<ShapeText>) => text && update({ text: { ...text, ...patch } })
  return (
    <>
      <Row label="Shape">
        <select value={spec.kind} onChange={(e) => update({ kind: e.target.value as ShapeKind, preset: undefined, adjust: undefined })}>
          {SHAPE_KINDS.filter((k) => LINE_KINDS.has(k) === isLine).map((k) => <option key={k} value={k}>{SHAPE_LABELS[k]}</option>)}
        </select>
      </Row>
      {!isLine && (
        <>
          <h4>Fill</h4>
          <Row label="Colour"><Color value={spec.fill} allowNone noneLabel="No fill" onChange={(fill) => update({ fill })} /></Row>
          <Row label="Transparency">
            <Field type="number" step={5} value={Math.round((spec.fillTransparency ?? 0) * 100)} onCommit={(v) => update({ fillTransparency: Math.max(0, Math.min(100, Number(v) || 0)) / 100 })} />%
          </Row>
        </>
      )}
      <h4>Line</h4>
      <Row label="Colour"><Color value={spec.line} allowNone noneLabel="No line" onChange={(line) => update({ line })} /></Row>
      <Row label="Width (pt)"><Field type="number" step={0.25} value={spec.lineWidth} onCommit={(v) => update({ lineWidth: Math.max(0, Number(v) || 0) })} /></Row>
      <Row label="Dash">
        <select value={spec.dash} onChange={(e) => update({ dash: e.target.value as Dash })}>
          {(['solid', 'dash', 'dot', 'dashDot', 'longDash'] as const).map((d) => <option key={d} value={d}>{{ solid: 'Solid', dash: 'Dash', dot: 'Round dot', dashDot: 'Dash dot', longDash: 'Long dash' }[d]}</option>)}
        </select>
      </Row>
      {isLine && (
        <>
          <Row label="Begin arrow"><HeadPicker value={spec.headEnd ?? 'none'} onChange={(headEnd) => update({ headEnd })} /></Row>
          <Row label="End arrow"><HeadPicker value={spec.tailEnd ?? 'none'} onChange={(tailEnd) => update({ tailEnd })} /></Row>
        </>
      )}
      <h4>Effects</h4>
      <Row label="Shadow"><input type="checkbox" checked={spec.shadow} onChange={(e) => update({ shadow: e.target.checked })} /></Row>
      <Row label="Flip">
        <div className="so-buttons">
          <button type="button" onClick={() => update({ flipH: !spec.flipH })}>Horizontal</button>
          <button type="button" onClick={() => update({ flipV: !spec.flipV })}>Vertical</button>
        </div>
      </Row>
      {text && (
        <>
          <h4>Text</h4>
          <Row label="Text"><textarea rows={3} style={{ flex: 1, font: 'inherit' }} defaultValue={text.text} key={text.text} onBlur={(e) => e.target.value !== text.text && setText({ text: e.target.value })} /></Row>
          <Row label="Font"><Field value={text.font} onCommit={(font) => font && setText({ font })} /></Row>
          <Row label="Size (pt)"><Field type="number" value={text.size} onCommit={(v) => setText({ size: Math.max(1, Number(v) || 11) })} /></Row>
          <Row label="Colour"><Color value={text.color} onChange={(color) => color && setText({ color })} /></Row>
          <Row label="Style">
            <div className="so-buttons">
              <button type="button" aria-pressed={text.bold} style={{ fontWeight: 'bold' }} onClick={() => setText({ bold: !text.bold })}>B</button>
              <button type="button" aria-pressed={text.italic} style={{ fontStyle: 'italic' }} onClick={() => setText({ italic: !text.italic })}>I</button>
              <button type="button" aria-pressed={text.underline} style={{ textDecoration: 'underline' }} onClick={() => setText({ underline: !text.underline })}>U</button>
            </div>
          </Row>
          <Row label="Horizontal">
            <select value={text.align} onChange={(e) => setText({ align: e.target.value as ShapeText['align'] })}>
              <option value="left">Left</option><option value="center">Centre</option><option value="right">Right</option>
            </select>
          </Row>
          <Row label="Vertical">
            <select value={text.vAlign} onChange={(e) => setText({ vAlign: e.target.value as ShapeText['vAlign'] })}>
              <option value="top">Top</option><option value="middle">Middle</option><option value="bottom">Bottom</option>
            </select>
          </Row>
        </>
      )}
      <Row label="Macro"><Field value={spec.macro ?? ''} placeholder="Action run on click (optional)" onCommit={(macro) => update({ macro: macro.trim() || undefined })} /></Row>
    </>
  )
}

function HeadPicker({ value, onChange }: { value: ArrowHead; onChange: (value: ArrowHead) => void }) {
  return (
    <select value={value} onChange={(e) => onChange(e.target.value as ArrowHead)}>
      <option value="none">None</option><option value="triangle">Arrow</option><option value="arrow">Open arrow</option><option value="oval">Oval</option>
    </select>
  )
}

function ControlSection({ spec, update }: { spec: ControlSpec; update: (change: Partial<ControlSpec>) => void }) {
  const k = spec.kind
  const labelled = k === 'button' || k === 'checkbox' || k === 'option' || k === 'groupbox' || k === 'label'
  const linked = k === 'checkbox' || k === 'option' || k === 'dropdown' || k === 'listbox' || k === 'scrollbar' || k === 'spinner'
  const ranged = k === 'scrollbar' || k === 'spinner'
  const num = (v: string) => (v.trim() === '' ? undefined : Number(v))
  return (
    <>
      <h4>Format Control — {CONTROL_LABELS[k]}</h4>
      {labelled && <Row label="Text"><Field value={spec.label} onCommit={(label) => update({ label })} /></Row>}
      {(k === 'dropdown' || k === 'listbox') && <Row label="Input range"><Field value={spec.inputRange ?? ''} placeholder="$A$1:$A$5" onCommit={(v) => update({ inputRange: v.trim() || undefined })} /></Row>}
      {linked && <Row label="Cell link"><Field value={spec.linkedCell ?? ''} placeholder="$D$2" onCommit={(v) => update({ linkedCell: v.trim() || undefined })} /></Row>}
      {k === 'option' && <p className="so-hint">Option buttons inside one group box share one cell link; it gets the number of the chosen button.</p>}
      {(k === 'checkbox' || k === 'option') && !spec.linkedCell && (
        <Row label="Value">
          <select value={spec.checked ?? 'unchecked'} onChange={(e) => update({ checked: e.target.value as ControlSpec['checked'] })}>
            <option value="unchecked">Unchecked</option><option value="checked">Checked</option>{k === 'checkbox' && <option value="mixed">Mixed</option>}
          </select>
        </Row>
      )}
      {ranged && (
        <>
          <Row label="Current value"><Field type="number" value={spec.value ?? 0} onCommit={(v) => update({ value: num(v) ?? 0 })} /></Row>
          <Row label="Minimum"><Field type="number" value={spec.min ?? 0} onCommit={(v) => update({ min: num(v) ?? 0 })} /></Row>
          <Row label="Maximum"><Field type="number" value={spec.max ?? 100} onCommit={(v) => update({ max: num(v) ?? 100 })} /></Row>
          <Row label="Incremental change"><Field type="number" value={spec.step ?? 1} onCommit={(v) => update({ step: Math.max(1, num(v) ?? 1) })} /></Row>
          {k === 'scrollbar' && <Row label="Page change"><Field type="number" value={spec.page ?? 10} onCommit={(v) => update({ page: Math.max(1, num(v) ?? 10) })} /></Row>}
        </>
      )}
      {k === 'dropdown' && <Row label="Drop-down lines"><Field type="number" value={spec.dropLines ?? 8} onCommit={(v) => update({ dropLines: Math.max(1, num(v) ?? 8) })} /></Row>}
      {k === 'button' && <Row label="Assign macro"><Field value={spec.macro ?? ''} placeholder="Action name" onCommit={(macro) => update({ macro: macro.trim() || undefined })} /></Row>}
      {k !== 'label' && k !== 'groupbox' && k !== 'button' && (
        <Row label="3-D shading"><input type="checkbox" checked={!!spec.threeD} onChange={(e) => update({ threeD: e.target.checked })} /></Row>
      )}
    </>
  )
}

function PictureSection({ spec, update }: { spec: PictureSpec; update: (change: Partial<PictureSpec>) => void }) {
  return (
    <>
      <h4>Linked Picture</h4>
      <Row label="Source"><Field value={spec.formula} placeholder="=Sheet1!$A$1:$C$5" onCommit={(formula) => formula.trim() && update({ formula: formula.trim().startsWith('=') ? formula.trim() : `=${formula.trim()}` })} /></Row>
      <Row label="Gridlines"><input type="checkbox" checked={!!spec.gridlines} onChange={(e) => update({ gridlines: e.target.checked })} /></Row>
      <Row label="Border"><Color value={spec.border ?? null} allowNone noneLabel="No border" onChange={(border) => update({ border })} /></Row>
    </>
  )
}

function LayoutSection({ controller, id }: { controller: ObjectsController; id: string }) {
  const box = controller.box(id)
  const anchor = controller.anchorType(id)
  return (
    <>
      <h4>Size</h4>
      {box && (
        <>
          <Row label="Width (px)"><Field type="number" value={Math.round(box.width)} onCommit={(v) => controller.setBox(id, { width: Number(v) || box.width })} /></Row>
          <Row label="Height (px)"><Field type="number" value={Math.round(box.height)} onCommit={(v) => controller.setBox(id, { height: Number(v) || box.height })} /></Row>
          <Row label="Rotation (°)"><Field type="number" step={15} value={controller.rotation(id)} onCommit={(v) => controller.rotate(id, Number(v) || 0)} /></Row>
        </>
      )}
      <h4>Arrange</h4>
      <div className="so-buttons">
        <button type="button" onClick={() => controller.arrange(id, 'front')}>Bring to Front</button>
        <button type="button" onClick={() => controller.arrange(id, 'forward')}>Bring Forward</button>
        <button type="button" onClick={() => controller.arrange(id, 'backward')}>Send Backward</button>
        <button type="button" onClick={() => controller.arrange(id, 'back')}>Send to Back</button>
      </div>
      <h4>Properties</h4>
      {([['1', 'Move and size with cells'], ['0', "Move but don't size with cells"], ['2', "Don't move or size with cells"]] as Array<[AnchorType, string]>).map(([value, label]) => (
        <div className="so-row" key={value}>
          <label style={{ width: 'auto' }}>
            <input type="radio" name="so-anchor" checked={anchor === value} onChange={() => controller.setAnchor(id, value)} /> {label}
          </label>
        </div>
      ))}
      <h4>Edit</h4>
      <div className="so-buttons">
        <button type="button" onClick={() => controller.duplicate(id)}>Duplicate</button>
        <button type="button" onClick={() => controller.remove(id)}>Delete</button>
      </div>
    </>
  )
}

/** Small previews of every shape, for the panel when nothing is selected. */
function InsertGallery({ controller }: { controller: ObjectsController }) {
  return (
    <>
      <h4>Insert a shape</h4>
      <div className="so-gallery">
        {SHAPE_KINDS.map((kind) => <ShapeButton key={kind} kind={kind} onClick={() => controller.beginInsertShape(kind)} />)}
      </div>
    </>
  )
}

export function ShapeButton({ kind, onClick }: { kind: ShapeKind; onClick: () => void }) {
  const { svg } = shapeSvg({ type: 'shape', kind, name: '', fill: LINE_KINDS.has(kind) ? null : '#9db3dc', line: '#2f528f', lineWidth: 1, dash: 'solid', shadow: false, flipH: false, flipV: false, text: null, tailEnd: kind === 'arrow' || kind === 'elbow' ? 'triangle' : 'none' }, 22, 16)
  return <button type="button" title={SHAPE_LABELS[kind]} onClick={onClick} dangerouslySetInnerHTML={{ __html: svg }} />
}
