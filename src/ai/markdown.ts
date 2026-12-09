/**
 * A small Markdown reader for Claude's replies. It produces a tree of plain data
 * that the panel turns into React elements, so text is always text: no HTML from a
 * reply (or from workbook content quoted in it) is ever injected into the page.
 * Links are kept only for http(s) and mailto addresses.
 */

export type Inline =
  | { type: 'text'; text: string }
  | { type: 'strong'; children: Inline[] }
  | { type: 'em'; children: Inline[] }
  | { type: 'code'; text: string }
  | { type: 'link'; href: string; children: Inline[] }

export type Block =
  | { type: 'paragraph'; children: Inline[] }
  | { type: 'heading'; level: number; children: Inline[] }
  | { type: 'list'; ordered: boolean; items: Inline[][] }
  | { type: 'code'; text: string }
  | { type: 'table'; header: Inline[][]; rows: Inline[][][] }

export function safeHref(href: string): string | null {
  const trimmed = href.trim()
  if (/^mailto:[^\s]+$/i.test(trimmed)) return trimmed
  try {
    const url = new URL(trimmed)
    return url.protocol === 'http:' || url.protocol === 'https:' ? url.href : null
  } catch {
    return null
  }
}

export function parseInline(source: string): Inline[] {
  const out: Inline[] = []
  let text = ''
  const flush = () => {
    if (text) out.push({ type: 'text', text })
    text = ''
  }
  let i = 0
  while (i < source.length) {
    const rest = source.slice(i)
    let match: RegExpExecArray | null
    if ((match = /^`([^`]+)`/.exec(rest))) {
      flush()
      out.push({ type: 'code', text: match[1] })
    } else if ((match = /^\*\*([^*]+(?:\*(?!\*)[^*]*)*)\*\*/.exec(rest)) || (match = /^__([^_]+)__/.exec(rest))) {
      flush()
      out.push({ type: 'strong', children: parseInline(match[1]) })
    } else if ((match = /^\*([^*\s][^*]*)\*/.exec(rest)) || (match = /^_([^_\s][^_]*)_(?![A-Za-z0-9])/.exec(rest))) {
      flush()
      out.push({ type: 'em', children: parseInline(match[1]) })
    } else if ((match = /^\[([^\]]+)\]\(([^)\s]+)\)/.exec(rest))) {
      flush()
      const href = safeHref(match[2])
      if (href) out.push({ type: 'link', href, children: parseInline(match[1]) })
      else out.push({ type: 'text', text: match[1] })
    } else if ((match = /^https?:\/\/[^\s<>()]+[^\s<>().,;:!?'"]/.exec(rest)) && (i === 0 || /\s|\(/.test(source[i - 1]))) {
      flush()
      const href = safeHref(match[0])
      out.push(href ? { type: 'link', href, children: [{ type: 'text', text: match[0] }] } : { type: 'text', text: match[0] })
    } else {
      text += source[i]
      i++
      continue
    }
    i += match[0].length
  }
  flush()
  return out
}

const cells = (line: string) => line.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => parseInline(c.trim()))

export function parseMarkdown(source: string): Block[] {
  const lines = source.replace(/\r\n/g, '\n').split('\n')
  const blocks: Block[] = []
  let paragraph: string[] = []
  const endParagraph = () => {
    if (paragraph.length) blocks.push({ type: 'paragraph', children: parseInline(paragraph.join('\n')) })
    paragraph = []
  }
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]
    if (/^\s*```/.test(line)) {
      endParagraph()
      const code: string[] = []
      while (++i < lines.length && !/^\s*```/.test(lines[i])) code.push(lines[i])
      blocks.push({ type: 'code', text: code.join('\n') })
      continue
    }
    const heading = /^(#{1,4})\s+(.*)$/.exec(line)
    if (heading) {
      endParagraph()
      blocks.push({ type: 'heading', level: heading[1].length, children: parseInline(heading[2]) })
      continue
    }
    if (/^\s*\|.*\|\s*$/.test(line) && /^\s*\|?\s*:?-{2,}/.test(lines[i + 1] ?? '')) {
      endParagraph()
      const header = cells(line)
      const rows: Inline[][][] = []
      i++
      while (i + 1 < lines.length && /^\s*\|.*\|\s*$/.test(lines[i + 1])) rows.push(cells(lines[++i]))
      blocks.push({ type: 'table', header, rows })
      continue
    }
    const item = /^\s*(?:([-*+])|(\d+)[.)])\s+(.*)$/.exec(line)
    if (item) {
      endParagraph()
      const ordered = !item[1]
      const items: Inline[][] = [parseInline(item[3])]
      while (i + 1 < lines.length) {
        const next = /^\s*(?:([-*+])|(\d+)[.)])\s+(.*)$/.exec(lines[i + 1])
        if (!next || !next[1] !== ordered) break
        items.push(parseInline(next[3]))
        i++
      }
      blocks.push({ type: 'list', ordered, items })
      continue
    }
    if (!line.trim()) endParagraph()
    else paragraph.push(line)
  }
  endParagraph()
  return blocks
}
