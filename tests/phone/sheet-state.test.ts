import { describe, expect, it } from 'vitest'
import { currentHeight, FLICK_VELOCITY, heightOf, INITIAL_SHEET, type SheetEvent, type SheetMetrics, sheetReducer, type SheetState, snapFor, TAP_SLOP } from '../../src/phone/sheet-state'

const metrics: SheetMetrics = { viewport: 800, peek: 112, topReserve: 56 }
const run = (events: SheetEvent[], from: SheetState = INITIAL_SHEET) => events.reduce((state, event) => sheetReducer(state, event, metrics), from)

describe('bottom sheet heights', () => {
  it('peek, half and full for a phone screen', () => {
    expect(heightOf('peek', metrics)).toBe(112)
    expect(heightOf('half', metrics)).toBe(400)
    expect(heightOf('full', metrics)).toBe(744)
  })

  it('never below peek or above the window on tiny screens', () => {
    const tiny = { viewport: 150, peek: 112, topReserve: 56 }
    expect(heightOf('half', tiny)).toBe(112)
    expect(heightOf('full', tiny)).toBe(112)
  })
})

describe('bottom sheet state machine', () => {
  it('starts at peek', () => {
    expect(INITIAL_SHEET.snap).toBe('peek')
    expect(currentHeight(INITIAL_SHEET, metrics)).toBe(112)
  })

  it('handle taps: peek → half → peek; full → half', () => {
    expect(run([{ type: 'toggle' }]).snap).toBe('half')
    expect(run([{ type: 'toggle' }, { type: 'toggle' }]).snap).toBe('peek')
    expect(run([{ type: 'set', snap: 'full' }, { type: 'toggle' }]).snap).toBe('half')
  })

  it('arrow keys step and stop at the ends; Esc goes back to peek', () => {
    expect(run([{ type: 'up' }]).snap).toBe('half')
    expect(run([{ type: 'up' }, { type: 'up' }, { type: 'up' }]).snap).toBe('full')
    expect(run([{ type: 'down' }]).snap).toBe('peek')
    expect(run([{ type: 'up' }, { type: 'up' }, { type: 'escape' }]).snap).toBe('peek')
  })

  it('a drag follows the finger and lets go at the nearest snap', () => {
    const dragging = run([{ type: 'dragStart', y: 700 }, { type: 'dragMove', y: 500 }])
    expect(dragging.dragHeight).toBe(312)
    expect(currentHeight(dragging, metrics)).toBe(312)
    // 312 is nearer half (400) than peek (112).
    expect(run([{ type: 'dragEnd', y: 500, velocity: 0 }], dragging)).toMatchObject({ snap: 'half', dragHeight: null, dragFrom: null })
    // Nearer peek.
    expect(run([{ type: 'dragStart', y: 700 }, { type: 'dragMove', y: 650 }, { type: 'dragEnd', y: 650, velocity: 0 }]).snap).toBe('peek')
    // All the way up.
    expect(run([{ type: 'dragStart', y: 700 }, { type: 'dragMove', y: 50 }, { type: 'dragEnd', y: 50, velocity: 0 }]).snap).toBe('full')
  })

  it('clamps the drag between peek and full', () => {
    expect(run([{ type: 'dragStart', y: 700 }, { type: 'dragMove', y: 900 }]).dragHeight).toBe(112)
    expect(run([{ type: 'dragStart', y: 700 }, { type: 'dragMove', y: -500 }]).dragHeight).toBe(744)
  })

  it('a quick flick goes one snap on in its direction even when short', () => {
    const up = run([{ type: 'dragStart', y: 700 }, { type: 'dragMove', y: 670 }, { type: 'dragEnd', y: 670, velocity: FLICK_VELOCITY + 0.1 }])
    expect(up.snap).toBe('half')
    const fromHalf = run([{ type: 'set', snap: 'half' }, { type: 'dragStart', y: 400 }, { type: 'dragMove', y: 430 }, { type: 'dragEnd', y: 430, velocity: -(FLICK_VELOCITY + 0.1) }])
    expect(fromHalf.snap).toBe('peek')
    expect(snapFor(410, 1, 'half', metrics)).toBe('full')
  })

  it('a press that does not move past the slop is a tap (toggle), not a drag', () => {
    const tap = run([{ type: 'dragStart', y: 700 }, { type: 'dragMove', y: 700 - (TAP_SLOP - 1) }])
    expect(tap.dragHeight).toBeNull()
    expect(run([{ type: 'dragEnd', y: 700 - (TAP_SLOP - 1), velocity: 0 }], tap).snap).toBe('half')
  })

  it('cancel puts it back where it was', () => {
    expect(run([{ type: 'set', snap: 'half' }, { type: 'dragStart', y: 400 }, { type: 'dragMove', y: 100 }, { type: 'dragCancel' }])).toMatchObject({ snap: 'half', dragHeight: null })
  })

  it('moves without a drag in progress change nothing', () => {
    expect(run([{ type: 'dragMove', y: 10 }])).toBe(INITIAL_SHEET)
    expect(run([{ type: 'dragEnd', y: 10, velocity: 3 }])).toBe(INITIAL_SHEET)
    // A no-op snap keeps the same object (React skips the render).
    expect(run([{ type: 'set', snap: 'peek' }])).toBe(INITIAL_SHEET)
  })
})
