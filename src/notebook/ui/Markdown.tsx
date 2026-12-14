/**
 * Notebook Markdown as React elements. Text is always text: nothing here sets
 * HTML. Links are http(s)/mailto (the reader drops the rest) and open in a new
 * tab without access to this page; pictures load only from embedded data,
 * blobs or the app's own origin (src/notebook/markdown.ts), others show their
 * alt text.
 */
import { Fragment } from 'react'
import { type Block, type Inline, parseNotebookMarkdown } from '../markdown'
import type { ShownValue } from '../values'

function InlineView({ nodes, values }: { nodes: Inline[]; values: ShownValue[] | undefined }) {
  return (
    <>
      {nodes.map((node, i) => {
        switch (node.type) {
          case 'text': return <Fragment key={i}>{node.text}</Fragment>
          case 'strong': return <strong key={i}><InlineView nodes={node.children} values={values} /></strong>
          case 'em': return <em key={i}><InlineView nodes={node.children} values={values} /></em>
          case 'code': return <code key={i}>{node.text}</code>
          case 'link': return <a key={i} href={node.href} target="_blank" rel="noopener noreferrer"><InlineView nodes={node.children} values={values} /></a>
          case 'ref': {
            const value = values?.[node.index]
            if (!value) return <span key={i} className="nb-ref nb-ref--pending" aria-label="Calculating">…</span>
            return <span key={i} className={`nb-ref nb-ref--${value.kind}`} data-ref-index={node.index}>{value.text}</span>
          }
          case 'image':
            return node.src
              ? <img key={i} className="nb-img" src={node.src} alt={node.alt} loading="lazy" referrerPolicy="no-referrer" />
              : <span key={i} className="nb-img-blocked" title="Pictures from other sites are not loaded">{node.alt ? `[${node.alt}]` : '[picture]'}</span>
        }
      })}
    </>
  )
}

export function NotebookMarkdown({ text, values }: { text: string; values?: ShownValue[] }) {
  const blocks: Block[] = parseNotebookMarkdown(text).blocks
  if (!blocks.length) return <p className="nb-md__empty">Empty text block.</p>
  return (
    <div className="nb-md">
      {blocks.map((block, i) => {
        switch (block.type) {
          case 'paragraph': return <p key={i}><InlineView nodes={block.children} values={values} /></p>
          case 'heading': {
            const level = Math.min(4, Math.max(1, block.level))
            const Tag = (['h2', 'h3', 'h4', 'h5'] as const)[level - 1]
            return <Tag key={i}><InlineView nodes={block.children} values={values} /></Tag>
          }
          case 'code': return <pre key={i}><code>{block.text}</code></pre>
          case 'list': {
            const items = block.items.map((item, j) => <li key={j}><InlineView nodes={item} values={values} /></li>)
            return block.ordered ? <ol key={i}>{items}</ol> : <ul key={i}>{items}</ul>
          }
          case 'table': return (
            <div key={i} className="nb-table-wrap">
              <table className="nb-table">
                <thead><tr>{block.header.map((cell, j) => <th key={j} scope="col"><InlineView nodes={cell} values={values} /></th>)}</tr></thead>
                <tbody>{block.rows.map((row, r) => <tr key={r}>{row.map((cell, j) => <td key={j}><InlineView nodes={cell} values={values} /></td>)}</tr>)}</tbody>
              </table>
            </div>
          )
        }
      })}
    </div>
  )
}
