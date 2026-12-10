import { describe, expect, it } from 'vitest'
import { arrowHeadPath, dashArray, shapeGeometry } from '../../src/objects/geometry'
import { optionGroups, placedObjects } from '../../src/objects/groups'
import {
  cellNumber, checkboxState, clampValue, createControl, createPicture, createShape, defaultSize, nextName, OBJECT_COMPONENT_KEY, readObject,
  SHAPE_KINDS,
} from '../../src/objects/model'
import { bleedOf, controlSvg, roughMeasure, shapeSvg, wrapLines } from '../../src/objects/svg'

describe('object specs', () => {
  it('creates every shape kind with Excel-like defaults that survive validation', () => {
    for (const kind of SHAPE_KINDS) {
      const spec = createShape(kind, `${kind} 1`)
      expect(readObject(spec)).toEqual(spec)
    }
    expect(createShape('rect', 'r').fill).toBe('#4472c4')
    expect(createShape('line', 'l')).toMatchObject({ fill: null, text: null, tailEnd: 'none' })
    expect(createShape('arrow', 'a').tailEnd).toBe('triangle')
    expect(createShape('textbox', 't').text).toMatchObject({ align: 'left', vAlign: 'top', color: '#000000' })
  })

  it('validates hand-edited data', () => {
    expect(readObject(null)).toBeNull()
    expect(readObject({ type: 'nope' })).toBeNull()
    expect(readObject({ type: 'picture' })).toBeNull()
    const shape = readObject({ type: 'shape', kind: 'bogus', fill: 'url(javascript:x)', lineWidth: 1e9, text: { text: 'x', size: -3 } })
    expect(shape).toMatchObject({ kind: 'rect', fill: '#4472c4', lineWidth: 100, text: { text: 'x', size: 1 } })
    expect(readObject({ type: 'picture', formula: 'Sheet1!A1:B2' })).toMatchObject({ formula: '=Sheet1!A1:B2' })
    const control = readObject({ type: 'control', kind: 'scrollbar', linkedCell: '$A$1', min: 5, max: 50, step: 'x' })
    expect(control).toMatchObject({ kind: 'scrollbar', linkedCell: '$A$1', min: 5, max: 50, step: 1 })
  })

  it('names new objects like Excel and sizes them by kind', () => {
    expect(nextName('Rectangle', ['Rectangle 1', 'Rectangle 2'])).toBe('Rectangle 3')
    expect(nextName('Check Box', [])).toBe('Check Box 1')
    expect(defaultSize(createControl('checkbox', 'c'))).toEqual({ width: 110, height: 22 })
    expect(defaultSize(createPicture('=A1:B2', 'p'))).toEqual({ width: 240, height: 120 })
  })

  it('reads linked cell values the way Excel controls do', () => {
    expect(checkboxState(true)).toBe('checked')
    expect(checkboxState(1)).toBe('checked')
    expect(checkboxState(false)).toBe('unchecked')
    expect(checkboxState('#N/A')).toBe('mixed')
    expect(cellNumber('12')).toBe(12)
    expect(cellNumber(true)).toBe(1)
    expect(cellNumber('x')).toBeNull()
    expect(clampValue({ min: 0, max: 10 }, 14)).toBe(10)
    expect(clampValue({ min: 10, max: 0 }, -3)).toBe(0)
    expect(clampValue({ min: 0, max: 10 }, 3.6)).toBe(4)
  })
})

describe('geometry', () => {
  it('draws closed outlines inside the box and lines corner to corner', () => {
    expect(shapeGeometry({ kind: 'rect' }, 100, 50).path).toBe('M0 0H100V50H0Z')
    const line = shapeGeometry({ kind: 'arrow' }, 100, 50)
    expect(line).toMatchObject({ open: true, path: 'M0 0L100 50' })
    expect(line.ends?.tail).toMatchObject({ x: 100, y: 50 })
    expect(shapeGeometry({ kind: 'elbow' }, 100, 50).path).toBe('M0 0H50V50H100')
    expect(shapeGeometry({ kind: 'triangle', adjust: { adj: 0 } }, 100, 50).path).toBe('M0 0L100 50L0 50Z')
    const star = shapeGeometry({ kind: 'star5' }, 100, 100).path
    expect(star.match(/L/g)).toHaveLength(9)
  })

  it('makes arrow heads and dashes', () => {
    expect(arrowHeadPath('none', { x: 0, y: 0, dx: 1, dy: 0 }, 2)).toBeNull()
    const head = arrowHeadPath('triangle', { x: 100, y: 0, dx: 1, dy: 0 }, 2)
    expect(head?.filled).toBe(true)
    expect(head?.path.startsWith('M100 0')).toBe(true)
    expect(arrowHeadPath('arrow', { x: 0, y: 0, dx: 1, dy: 0 }, 2)?.filled).toBe(false)
    expect(dashArray('solid', 2)).toBeNull()
    expect(dashArray('dash', 2)).toBe('8 6')
  })
})

describe('svg', () => {
  it('wraps text to the box and keeps line breaks', () => {
    expect(wrapLines('one two three four', 40, '14px Arial', roughMeasure)).toEqual(['one', 'two', 'three', 'four'])
    expect(wrapLines('a\nb', 400, '14px Arial', roughMeasure)).toEqual(['a', 'b'])
    expect(wrapLines('abcdefghijkl', 30, '14px Arial', roughMeasure).length).toBeGreaterThan(2)
  })

  it('draws a shape with fill, outline, shadow, arrow heads and text', () => {
    const spec = { ...createShape('roundRect', 'r'), shadow: true, text: { ...createShape('roundRect', 'r').text!, text: 'Hello & <world>' } }
    const { svg, bleed } = shapeSvg(spec, 120, 60)
    expect(bleed).toBeGreaterThan(0)
    expect(svg).toContain('fill="#4472c4"')
    expect(svg).toContain('rgba(0,0,0,0.28)')
    expect(svg).toContain('Hello &amp;')
    expect(svg).toContain('&lt;world&gt;')
    expect(svg).toMatch(/^<svg xmlns/)
    const arrow = shapeSvg({ ...createShape('arrow', 'a'), headEnd: 'oval' }, 100, 40).svg
    expect(arrow.match(/<path/g)).toHaveLength(3)
    const turned = shapeSvg(createShape('rect', 'r'), 100, 40, { rotation: 30 }).svg
    expect(turned).toContain('rotate(30 50 20)')
    expect(bleedOf(createShape('callout', 'c'), 100, 100)).toBeGreaterThan(12)
  })

  it('draws controls in their state', () => {
    const check = controlSvg(createControl('checkbox', 'Check Box 1'), { checked: 'checked', value: 0, items: [] }, 110, 22)
    expect(check).toContain('Check Box 1')
    expect(check).toContain('stroke-width="1.6"')
    const list = controlSvg(createControl('listbox', 'List'), { checked: 'unchecked', value: 2, items: ['a', 'b', 'c'] }, 100, 60)
    expect(list).toContain('#0078d7')
    const drop = controlSvg(createControl('dropdown', 'Drop'), { checked: 'unchecked', value: 3, items: ['a', 'b', 'Cherry'] }, 100, 22)
    expect(drop).toContain('Cherry')
    expect(controlSvg(createControl('scrollbar', 's'), { checked: 'unchecked', value: 50, items: [] }, 160, 18)).toContain('<svg')
  })
})

describe('option groups', () => {
  const option = (id: string, left: number, top: number, linkedCell?: string) => ({ id, spec: { ...createControl('option', id), linkedCell }, box: { left, top, width: 80, height: 20 } })
  const box = (id: string, left: number, top: number) => ({ id, spec: createControl('groupbox', id), box: { left, top, width: 200, height: 100 } })

  it('groups option buttons by the group box around them, in z-order, sharing the first link', () => {
    const groups = optionGroups([
      box('g1', 0, 0),
      option('a', 10, 10),
      option('b', 10, 40, '$C$1'),
      option('c', 400, 10),
      option('d', 400, 40, '$D$1'),
    ])
    expect(groups).toEqual([
      { groupBox: 'g1', members: ['a', 'b'], linkedCell: '$C$1' },
      { groupBox: null, members: ['c', 'd'], linkedCell: '$D$1' },
    ])
  })

  it('reads placed objects from a drawing map in order, skipping other drawings', () => {
    const data = {
      x: { componentKey: OBJECT_COMPONENT_KEY, data: { object: createShape('rect', 'R') }, transform: { left: 1, top: 2, width: 3, height: 4 } },
      chart: { componentKey: 'sheet-chart', data: {} },
      y: { componentKey: OBJECT_COMPONENT_KEY, data: { object: createControl('option', 'O') }, transform: { left: 5, top: 6, width: 7, height: 8 } },
    }
    expect(placedObjects(data, ['y', 'chart', 'x']).map((p) => [p.id, p.box.left])).toEqual([['y', 5], ['x', 1]])
  })
})
