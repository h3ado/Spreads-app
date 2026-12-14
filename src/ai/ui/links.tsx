/**
 * Cell references in replies as buttons that show the cell (src/ai/review/links.ts decides
 * which references may link: only those the app sent). React elements only, never HTML.
 */
import { Fragment } from 'react'
import { conversationRefs, type LinkTarget, linkifyRefs, type RefIndex } from '../review/links'
import type { AssistantController } from '../runtime'

/** Cell references the app sent to Claude become buttons that show the cell (src/ai/review/links.ts). */
export interface RefLinks {
  index: RefIndex
  open(target: LinkTarget): void
}

export function RefButton({ text, target, links, code = false }: { text: string; target: LinkTarget; links: RefLinks; code?: boolean }) {
  return (
    <button type="button" className="ai-cellref" title={`Show ${text} on the grid`} onClick={() => links.open(target)}>
      {code ? <code>{text}</code> : text}
    </button>
  )
}

/** Text with the known cell references as buttons; everything else stays text. */
export function LinkedText({ text, links }: { text: string; links: RefLinks | null }) {
  if (!links || !links.index.size) return <>{text}</>
  return (
    <>
      {linkifyRefs(text, links.index).map((piece, i) => (piece.type === 'ref'
        ? <RefButton key={i} text={piece.text} target={piece.target} links={links} />
        : <Fragment key={i}>{piece.text}</Fragment>))}
    </>
  )
}

const linkCache = new WeakMap<AssistantController, RefLinks>()

/** Links for the conversation's references (those the app sent: explain payloads, audit findings). */
export function controllerLinks(controller: AssistantController): RefLinks {
  let links = linkCache.get(controller)
  if (!links) {
    links = { index: conversationRefs, open: (target) => controller.revealRef(target) }
    linkCache.set(controller, links)
  }
  return links
}

