/**
 * The icon kit (see CLAUDE.md › Icon kit): detailed, many-coloured icons drawn on a 16 px and a
 * 32 px grid, coloured by the --ico-* palette in ./icons.css.
 *
 *   icon(name, size)        a React <svg> (createElement, so the formula worker's bundle never needs JSX)
 *   iconDom(name, size)     the same as a DOM node
 *   installIconKit(icons)   makes Univer's IconManager answer with the kit's drawing for every key
 *                           the kit draws, Univer's own (BoldIcon…) and the app's (wb-styles-icon…)
 */
import { createElement, type ReactElement } from 'react'
import { addArt, ART } from './art'
import { rootAttrs, toDom, toReact, type RenderOptions } from './kit'
import './icons.css'

export type { RenderOptions } from './kit'

/** Every key the kit draws so far (all of them once `loadAllArt` has resolved). */
export const iconKeys = (): string[] => Object.keys(ART)

let allArt: Promise<void> | null = null
/** Fetches the other tabs' drawings (a lazy chunk); resolves once every key is drawn. */
export function loadAllArt(): Promise<void> {
  allArt ??= Promise.all([import('./art-tabs-a'), import('./art-tabs-b'), import('./art-tabs-c')]).then(([a, b, c]) => addArt(a.ART_TABS_A, b.ART_TABS_B, c.ART_TABS_C))
  return allArt
}

export const hasIcon = (name: string): boolean => Object.prototype.hasOwnProperty.call(ART, name)
/** Whether the kit has a separate 32 px drawing of this icon. */
export const hasLargeIcon = (name: string): boolean => hasIcon(name) && !!ART[name].l

const DEFAULT_CHANNEL = 'var(--univer-primary-600, #2a7ad6)'

function pick(name: string, size: number) {
  const art = ART[name]
  const large = size >= 24 && !!art.l
  return { grid: (large ? 32 : 16) as 16 | 32, shapes: large ? art.l! : art.s }
}

/** The icon as a React <svg>, `size` px square (16 and 32 are drawn; other sizes scale the nearer one). */
export function icon(name: string, size = 16, opts: RenderOptions = {}): ReactElement | null {
  if (!hasIcon(name)) return null
  const { grid, shapes } = pick(name, size)
  return createElement('svg', { ...rootAttrs(grid, size, opts), style: opts.style }, ...(toReact(createElement as never, shapes, opts.channel ?? DEFAULT_CHANNEL) as ReactElement[]))
}

/** The icon as an <svg> DOM node. */
export function iconDom(name: string, size = 16, doc: Document = document, opts: RenderOptions = {}): SVGSVGElement | null {
  if (!hasIcon(name)) return null
  const { grid, shapes } = pick(name, size)
  const svg = doc.createElementNS('http://www.w3.org/2000/svg', 'svg')
  for (const [k, v] of Object.entries(rootAttrs(grid, size, opts))) {
    svg.setAttribute(k === 'className' ? 'class' : k.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`), String(v))
  }
  svg.append(...toDom(doc, shapes, opts.channel ?? DEFAULT_CHANNEL))
  return svg
}

/** Props Univer passes to an icon component (CustomLabel: size as style, the colour bar as extend.colorChannel1). */
interface UniverIconProps {
  className?: string
  style?: { width?: number | string; height?: number | string } & Record<string, unknown>
  extend?: { colorChannel1?: string }
}

const components = new Map<string, (props: UniverIconProps) => ReactElement | null>()

/** A Univer icon component drawing `name`: 32 px art when Univer asks for 24 px or more. */
export function univerIcon(name: string): (props: UniverIconProps) => ReactElement | null {
  let component = components.get(name)
  if (!component) {
    component = (props: UniverIconProps) => {
      const width = Number.parseFloat(String(props.style?.width ?? 16)) || 16
      return icon(name, width, { className: props.className, style: props.style, channel: props.extend?.colorChannel1 })
    }
    components.set(name, component)
  }
  return component
}

/** The bit of Univer's IconManager the kit uses (structural, so this file needs no Univer import). */
export interface IconRegistry {
  get(name: string): unknown
  has(name: string): boolean
}

/**
 * Univer's IconManager keeps one component per key and `register` replaces an existing one (with a
 * warning), so the last plugin to register wins. Rather than race every plugin, the kit answers
 * first: `get`/`has` are wrapped on the instance, so the kit's drawing is used for every key it
 * draws, whenever the other one was registered. Returns the undo.
 */
export function installIconKit(icons: IconRegistry): () => void {
  // The other tabs' drawings: fetched right after start-up, before anyone opens another tab.
  void loadAllArt().catch(() => undefined)
  const target = icons as Partial<IconRegistry>
  const own = { get: Object.getOwnPropertyDescriptor(icons, 'get'), has: Object.getOwnPropertyDescriptor(icons, 'has') }
  const get = icons.get.bind(icons)
  const has = icons.has.bind(icons)
  target.get = (name: string) => (hasIcon(name) ? univerIcon(name) : get(name))
  target.has = (name: string) => hasIcon(name) || has(name)
  return () => {
    for (const key of ['get', 'has'] as const) {
      if (own[key]) Object.defineProperty(icons, key, own[key]!)
      else delete target[key]
    }
  }
}
