import { describe, expect, it } from 'vitest'
import type { Item } from '../../../src/ai/loop'

// The panel's CSS and the icon kit's CSS are ignored by Vitest's node environment.
const { turnStarts } = await import('../../../src/ai/ui/controls')

const user = (id: string): Item => ({ kind: 'user', id, text: 'hello' })
const text = (id: string, body = 'reply'): Item => ({ kind: 'text', id, text: body, done: true })
const step = (id: string): Item => ({ kind: 'step', id, label: 'Read A1', status: 'done' })
const thinking = (id: string): Item => ({ kind: 'thinking', id, text: '', done: true })
const notice = (id: string): Item => ({ kind: 'notice', id, tone: 'info', text: 'Stopped.' })

describe('turnStarts (where the "Claude" mark is shown)', () => {
  it('marks the first Claude item after each user message', () => {
    const items = [user('u1'), thinking('t1'), step('s1'), text('x1'), user('u2'), text('x2'), text('x3')]
    expect([...turnStarts(items)]).toEqual(['t1', 'x2'])
  })

  it('marks the first item when the conversation starts without a user message (a task step)', () => {
    expect([...turnStarts([step('s1'), text('x1')])]).toEqual(['s1'])
  })

  it('skips notices and replies that have no text yet', () => {
    const items = [user('u1'), notice('n1'), text('empty', ''), text('x1'), notice('n2')]
    expect([...turnStarts(items)]).toEqual(['x1'])
  })

  it('marks nothing for user messages and notices alone', () => {
    expect(turnStarts([user('u1'), notice('n1')]).size).toBe(0)
    expect(turnStarts([]).size).toBe(0)
  })
})
