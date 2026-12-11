/**
 * @mention autocomplete in comment editors. Univer's open-source comment editor
 * renders @mentions (MENTION custom ranges) but offers no way to type one; this
 * watches the focused comment editor and, after "@", lists the people who can
 * open the shared workbook. Picking one replaces "@query" with a mention range
 * whose id is that person's user id; when the comment is saved the mutation
 * carries it (normalize.ts) and the server notifies them (hub.mjs).
 */
import type { IDocumentData, Injector } from '@univerjs/presets'
import { CustomRangeType } from '@univerjs/presets'
import { IEditorService } from '@univerjs/preset-sheets-core'
import type { PublicUser } from './client'
import type { CollabController } from './session'

const QUERY = /@([^\s@]{0,30})$/

interface Open {
  editorId: string
  start: number
  end: number
  matches: PublicUser[]
  index: number
}

export class MentionAutocomplete {
  private readonly popup = document.createElement('div')
  private open: Open | null = null
  private readonly onKeyUp = (event: KeyboardEvent) => this.check(event)
  // Text can arrive without key events (IME, paste, dictation): check after the editor has taken it.
  private readonly onInput = () => setTimeout(() => this.check({ key: '' } as KeyboardEvent), 0)
  private readonly onKeyDown = (event: KeyboardEvent) => this.key(event)
  private readonly onPointer = (event: PointerEvent) => {
    if (!this.popup.contains(event.target as Node)) this.close()
  }

  constructor(private readonly injector: Injector, private readonly controller: CollabController) {
    this.popup.className = 'cb-mention'
    this.popup.setAttribute('role', 'listbox')
    this.popup.setAttribute('aria-label', 'People to mention')
    document.addEventListener('keyup', this.onKeyUp, true)
    document.addEventListener('input', this.onInput, true)
    document.addEventListener('keydown', this.onKeyDown, true)
    document.addEventListener('pointerdown', this.onPointer, true)
  }

  private editor() {
    const editor = this.injector.get(IEditorService).getFocusEditor()
    return editor && editor.getEditorId().includes('COMMENT_EDITOR') ? editor : null
  }

  private check(event: KeyboardEvent): void {
    if (['ArrowUp', 'ArrowDown', 'Enter', 'Tab', 'Escape'].includes(event.key) && this.open) return
    const editor = this.editor()
    const { doc, members, user } = this.controller.state
    if (!editor || !doc) return this.close()
    const body = editor.getDocumentData().body
    const range = editor.getSelectionRanges()[0]
    if (!body || !range || !range.collapsed) return this.close()
    const before = body.dataStream.slice(0, range.startOffset)
    const match = QUERY.exec(before)
    if (!match) return this.close()
    const query = match[1].toLowerCase()
    const matches = members.filter((member) => member.id !== user?.id && member.name.toLowerCase().includes(query)).slice(0, 8)
    if (!matches.length) return this.close()
    const index = this.open && this.open.editorId === editor.getEditorId() ? Math.min(this.open.index, matches.length - 1) : 0
    this.open = { editorId: editor.getEditorId(), start: range.startOffset - match[0].length, end: range.startOffset, matches, index }
    this.render()
  }

  private key(event: KeyboardEvent): void {
    if (!this.open) return
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      this.open.index = (this.open.index + (event.key === 'ArrowDown' ? 1 : -1) + this.open.matches.length) % this.open.matches.length
      this.render()
    } else if (event.key === 'Enter' || event.key === 'Tab') {
      this.pick(this.open.matches[this.open.index])
    } else if (event.key === 'Escape') {
      this.close()
    } else return
    event.preventDefault()
    event.stopImmediatePropagation()
  }

  /** Replaces "@query" with a mention of `user`, followed by a space. */
  pick(user: PublicUser): void {
    const open = this.open
    const editor = this.editor()
    this.close()
    if (!open || !editor || editor.getEditorId() !== open.editorId) return
    const data = editor.getDocumentData() as IDocumentData
    const body = data.body
    if (!body) return
    const label = `@${user.name}`
    const inserted = `${label} `
    const delta = inserted.length - (open.end - open.start)
    const shift = <T extends { startIndex: number }>(items: T[] | undefined): T[] | undefined => items?.map((item) => (item.startIndex >= open.end ? { ...item, startIndex: item.startIndex + delta } : item))
    const ranges = (body.customRanges ?? []).filter((r) => r.endIndex < open.start || r.startIndex >= open.end).map((r) => (r.startIndex >= open.end ? { ...r, startIndex: r.startIndex + delta, endIndex: r.endIndex + delta } : r))
    ranges.push({ rangeId: user.id, rangeType: CustomRangeType.MENTION, startIndex: open.start, endIndex: open.start + label.length - 1, properties: {}, wholeEntity: true } as (typeof ranges)[number])
    ranges.sort((a, b) => a.startIndex - b.startIndex)
    const next: IDocumentData = {
      ...data,
      body: {
        ...body,
        dataStream: body.dataStream.slice(0, open.start) + inserted + body.dataStream.slice(open.end),
        customRanges: ranges,
        paragraphs: shift(body.paragraphs),
        sectionBreaks: shift(body.sectionBreaks),
        textRuns: body.textRuns?.map((run) => (run.st >= open.end ? { ...run, st: run.st + delta, ed: run.ed + delta } : run)),
      },
    }
    editor.setDocumentData(next)
    const caret = open.start + inserted.length
    editor.setSelectionRanges([{ startOffset: caret, endOffset: caret }])
    editor.focus()
  }

  private render(): void {
    if (!this.open) return
    this.popup.replaceChildren(...this.open.matches.map((member, i) => {
      const item = document.createElement('button')
      item.type = 'button'
      item.className = `cb-mention__item${i === this.open!.index ? ' cb-mention__item--active' : ''}`
      item.setAttribute('role', 'option')
      item.setAttribute('aria-selected', String(i === this.open!.index))
      const dot = document.createElement('span')
      dot.className = 'cb-avatar cb-avatar--small'
      dot.style.background = member.color
      dot.textContent = member.name.slice(0, 1).toUpperCase()
      item.append(dot, document.createTextNode(member.name))
      item.addEventListener('mousedown', (event) => {
        event.preventDefault()
        this.pick(member)
      })
      return item
    }))
    if (!this.popup.isConnected) document.body.appendChild(this.popup)
    // Beside the focused comment editor (the comment card in the panel or popup).
    const anchor = (document.activeElement && document.activeElement !== document.body ? document.activeElement : null)?.closest('[data-u-comp], .univer-relative, div') as HTMLElement | null
    const rect = anchor?.getBoundingClientRect()
    const x = rect ? Math.min(window.innerWidth - 220, rect.left) : window.innerWidth / 2
    const y = rect ? Math.min(window.innerHeight - 40 * this.open.matches.length - 10, rect.bottom + 4) : window.innerHeight / 2
    this.popup.style.left = `${Math.max(4, x)}px`
    this.popup.style.top = `${Math.max(4, y)}px`
  }

  close(): void {
    this.open = null
    this.popup.remove()
  }

  isOpen(): boolean {
    return !!this.open
  }

  dispose(): void {
    this.close()
    document.removeEventListener('keyup', this.onKeyUp, true)
    document.removeEventListener('input', this.onInput, true)
    document.removeEventListener('keydown', this.onKeyDown, true)
    document.removeEventListener('pointerdown', this.onPointer, true)
  }
}
