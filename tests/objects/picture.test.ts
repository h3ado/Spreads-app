import { describe, expect, it } from 'vitest'
import { layoutRange, layoutSvg, parsePictureFormula, rangeSize } from '../../src/objects/picture'
import { cameraRange } from '../../src/io/xlsx/shapes'
import { ctrlPropXml, vmlControlShape } from '../../src/io/xlsx/controls'
import { createControl } from '../../src/objects/model'
import { fakeSheet, plainStyle } from '../print/helpers'

describe('linked pictures', () => {
  it('reads the source formula', () => {
    expect(parsePictureFormula('=Sheet1!$A$1:$C$5')).toEqual({ sheet: 'Sheet1', range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 } })
    expect(parsePictureFormula("='My Data'!B2")).toMatchObject({ sheet: 'My Data', range: { startRow: 1, startColumn: 1 } })
    expect(parsePictureFormula('=$A$1:$B$2')).toMatchObject({ sheet: null })
    expect(parsePictureFormula('=SUM(A1)')).toBeNull()
  })

  it('lays the range out as one page of its own size, with values and formatting', () => {
    const sheet = fakeSheet({
      cells: {
        A1: { text: 'Item', kind: 'text', style: plainStyle({ fill: '#ffe699', font: { family: 'Arial', size: 11, bold: true, italic: false, underline: false, strike: false } }) },
        B1: 'Qty',
        A2: 'Apple',
        B2: 3,
        D9: 'outside',
      },
    })
    const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
    const layout = layoutRange(sheet, range)
    expect(rangeSize(sheet, range)).toEqual({ width: 96, height: 30 })
    expect(layout).toMatchObject({ width: 96, height: 30 })
    const texts = layout.items.filter((item) => item.t === 'text').map((item) => (item as { text: string }).text)
    expect(texts).toEqual(['Item', 'Qty', 'Apple', '3'])
    expect(layout.items.some((item) => item.t === 'rect' && item.fill === '#ffe699')).toBe(true)
    // No gridlines unless asked.
    expect(layout.items.some((item) => item.t === 'line')).toBe(false)
    expect(layoutRange(sheet, range, { gridlines: true }).items.some((item) => item.t === 'line')).toBe(true)

    const svg = layoutSvg(layout, 192, 60, { scale: 2, border: '#000000' })
    expect(svg).toContain('width="384" height="120" viewBox="0 0 96 30" preserveAspectRatio="none"')
    expect(svg).toContain('>Apple</tspan>')
    expect(svg).toContain('font-weight="bold"')
    expect(svg).toContain('fill="#ffe699"')
    expect(svg).toContain('stroke="#000000"')
  })

  it('writes the camera range without the sheet name when the source is on the same sheet', () => {
    expect(cameraRange('=Data!$A$1:$B$4', 'Data')).toBe('$A$1:$B$4')
    expect(cameraRange("='My Data'!$A$1", 'My Data')).toBe('$A$1')
    expect(cameraRange('=Source!$A$1:$B$4', 'Report')).toBe('Source!$A$1:$B$4')
  })
})

describe('form control parts', () => {
  const placement = { anchorType: '0' as const, from: { column: 1, columnOffset: 0, row: 2, rowOffset: 0 }, to: { column: 3, columnOffset: 10, row: 3, rowOffset: 0 }, left: 46 + 64, top: 60, width: 138, height: 20 }

  it('writes formControlPr as Excel does', () => {
    expect(ctrlPropXml({ ...createControl('checkbox', 'c'), linkedCell: '=$A$1', checked: 'mixed' })).toContain('<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" checked="Mixed" fmlaLink="$A$1" lockText="1" noThreeD="1"/>')
    expect(ctrlPropXml({ ...createControl('option', 'o'), threeD: true }, { firstButton: true, link: '$B$1' })).toContain('objectType="Radio" firstButton="1" fmlaLink="$B$1" lockText="1"/>')
    expect(ctrlPropXml({ ...createControl('spinner', 's'), step: 5 })).toContain('objectType="Spin" dx="16" inc="5" max="100" min="0" page="10" val="0"')
    expect(ctrlPropXml(createControl('groupbox', 'g'))).toContain('objectType="GBox" noThreeD="1"')
  })

  it('writes the legacy VML shape with Excel\'s anchor and client data', () => {
    const vml = vmlControlShape({ spec: { ...createControl('listbox', 'List Box 1'), inputRange: '$A$1:$A$5', linkedCell: '$C$1', value: 2 }, placement, shapeId: 1030, firstButton: false }, 3)
    expect(vml).toContain('<v:shape id="_x0000_s1030" type="#_x0000_t201" style="position:absolute;margin-left:48pt;margin-top:30pt;width:103.5pt;height:15pt;z-index:3"')
    expect(vml).toContain('<x:ClientData ObjectType="List"><x:MoveWithCells/><x:Anchor>1, 0, 2, 0, 3, 10, 3, 0</x:Anchor>')
    expect(vml).toContain('<x:FmlaLink>$C$1</x:FmlaLink><x:FmlaRange>$A$1:$A$5</x:FmlaRange><x:Sel>2</x:Sel><x:SelType>Single</x:SelType><x:NoThreeD/>')
    const button = vmlControlShape({ spec: { ...createControl('button', 'Button 1'), label: 'Go & run', macro: 'DoIt' }, placement: { ...placement, anchorType: '1' }, shapeId: 1031, firstButton: false }, 4)
    expect(button).toContain('<x:MoveWithCells/><x:SizeWithCells/>')
    expect(button).toContain('Go &amp; run')
    expect(button).toContain('<x:FmlaMacro>DoIt</x:FmlaMacro>')
  })
})
