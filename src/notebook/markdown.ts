/**
 * Notebook markdown: the assistant's safe Markdown reader (src/ai/markdown.ts)
 * plus two things notebooks need, both turned into plain data:
 *
 *  - live references `{{=Sales!B2}}`, `{{Revenue}}` (a defined name) and
 *    `{{=SUM(B2:B9) | $#,##0.00}}` (with a number format), which the view fills
 *    with values the formula engine calculated;
 *  - pictures `![alt](src)`, kept only when the address is embedded data, a
 *    blob or on the app's own origin (src/security/urls.ts); anything else is
 *    shown as its alt text and never loaded.
 *
 * Both are swapped for private-use placeholders before the Markdown is read, so
 * a `*` or `|` inside a formula cannot turn into emphasis or a table cell, and
 * swapped back afterwards. Nothing here produces HTML: the result is a tree of
 * text, links (http, https and mailto only) and the two node kinds above.
 */
import { type Block as MdBlock, type Inline as MdInline, parseMarkdown } from '../ai/markdown'
import { isLocalPictureUrl } from '../security/urls'

export interface InlineRef {
  /** The text between the braces, as written. */
  source: string
  /** Formula text with "=" (a name becomes `=Name`); null when the reference cannot be a formula. */
  formula: string | null
  /** Number format after ` | `, or ''. */
  format: string
}

export type Inline =
  | Exclude<MdInline, { type: 'strong' } | { type: 'em' } | { type: 'link' }>
  | { type: 'strong'; children: Inline[] }
  | { type: 'em'; children: Inline[] }
  | { type: 'link'; href: string; children: Inline[] }
  | { type: 'ref'; index: number }
  | { type: 'image'; src: string | null; alt: string }

export type Block =
  | { type: 'paragraph'; children: Inline[] }
  | { type: 'heading'; level: number; children: Inline[] }
  | { type: 'list'; ordered: boolean; items: Inline[][] }
  | { type: 'code'; text: string }
  | { type: 'table'; header: Inline[][]; rows: Inline[][][] }

export interface ParsedText {
  blocks: Block[]
  refs: InlineRef[]
}

const OPEN = '\uE000'
const CLOSE = '\uE001'
const IMAGE_MARK = '\uE002'
const TOKEN = /\uE000(\d+)\uE001|\uE002(\d+)\uE001/g

/** A defined name or a plain reference that may be written without "=". */
const BARE = /^(?:'[^']+'|[A-Za-z_\\][\w.]*)!?\$?[A-Za-z_\\]?[\w.$:]*$/

/** Splits `formula | format` at the last bar outside quotes. */
export function splitFormat(text: string): [string, string] {
  let quoted = false
  let bar = -1
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '"') quoted = !quoted
    else if (text[i] === '|' && !quoted) bar = i
  }
  return bar < 0 ? [text.trim(), ''] : [text.slice(0, bar).trim(), text.slice(bar + 1).trim()]
}

export function parseRef(source: string): InlineRef {
  const [body, format] = splitFormat(source)
  if (body.startsWith('=')) return { source, formula: body.length > 1 ? body : null, format }
  if (body && BARE.test(body)) return { source, formula: `=${body}`, format }
  return { source, formula: null, format }
}

/** Every `{{…}}` in a text, in order (the same indexes `parseNotebookMarkdown` gives). */
export function findRefs(text: string): InlineRef[] {
  const refs: InlineRef[] = []
  String(text ?? '').replace(/\{\{([\s\S]*?)\}\}/g, (_m, inner: string) => {
    refs.push(parseRef(inner))
    return ''
  })
  return refs
}

interface Prepared {
  text: string
  refs: InlineRef[]
  images: Array<{ alt: string; src: string; source: string }>
}

function prepare(source: string): Prepared {
  const refs: InlineRef[] = []
  const images: Prepared['images'] = []
  // Placeholder characters in the source itself are dropped, so nothing can forge one.
  let text = String(source ?? '').replace(/[\uE000-\uE002]/g, '')
  text = text.replace(/\{\{([\s\S]*?)\}\}/g, (_m, inner: string) => {
    refs.push(parseRef(inner))
    return `${OPEN}${refs.length - 1}${CLOSE}`
  })
  text = text.replace(/!\[([^\]\n]*)\]\(([^)\s]*)\)/g, (match, alt: string, src: string) => {
    images.push({ alt, src, source: match })
    return `${IMAGE_MARK}${images.length - 1}${CLOSE}`
  })
  return { text, refs, images }
}

/** Puts placeholders back as written (inside code, where nothing is live). */
function restore(text: string, prepared: Prepared): string {
  return text.replace(TOKEN, (_m, ref?: string, image?: string) => (ref !== undefined ? `{{${prepared.refs[Number(ref)]?.source ?? ''}}}` : prepared.images[Number(image)]?.source ?? ''))
}

function inlines(nodes: MdInline[], prepared: Prepared): Inline[] {
  const out: Inline[] = []
  for (const node of nodes) {
    switch (node.type) {
      case 'text': {
        let last = 0
        for (const match of node.text.matchAll(TOKEN)) {
          if (match.index! > last) out.push({ type: 'text', text: node.text.slice(last, match.index) })
          if (match[1] !== undefined) out.push({ type: 'ref', index: Number(match[1]) })
          else {
            const image = prepared.images[Number(match[2])]
            if (image) out.push({ type: 'image', alt: restore(image.alt, prepared), src: isLocalPictureUrl(image.src) ? image.src.trim() : null })
          }
          last = match.index! + match[0].length
        }
        if (last < node.text.length) out.push({ type: 'text', text: node.text.slice(last) })
        break
      }
      case 'code':
        out.push({ type: 'code', text: restore(node.text, prepared) })
        break
      case 'strong':
      case 'em':
        out.push({ type: node.type, children: inlines(node.children, prepared) })
        break
      case 'link':
        out.push({ type: 'link', href: node.href, children: inlines(node.children, prepared) })
        break
    }
  }
  return out
}

/** Reads notebook Markdown into plain data (see the top of this file). */
export function parseNotebookMarkdown(source: string): ParsedText {
  const prepared = prepare(source)
  const blocks: Block[] = parseMarkdown(prepared.text).map((block: MdBlock): Block => {
    switch (block.type) {
      case 'paragraph':
      case 'heading':
        return { ...block, children: inlines(block.children, prepared) }
      case 'list':
        return { ...block, items: block.items.map((item) => inlines(item, prepared)) }
      case 'table':
        return { type: 'table', header: block.header.map((cell) => inlines(cell, prepared)), rows: block.rows.map((row) => row.map((cell) => inlines(cell, prepared))) }
      case 'code':
        return { type: 'code', text: restore(block.text, prepared) }
    }
  })
  return { blocks, refs: prepared.refs }
}

/** Plain text of inline nodes, with live values filled in (for PDF and Markdown export). */
export function inlineText(nodes: Inline[], value: (index: number) => string): string {
  return nodes.map((node) => {
    switch (node.type) {
      case 'text':
      case 'code':
        return node.text
      case 'ref':
        return value(node.index)
      case 'image':
        return node.alt
      default:
        return inlineText(node.children, value)
    }
  }).join('')
}
