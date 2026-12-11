import type { IWorkbookData } from '@univerjs/presets'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { FileReport } from '../../src/io/index'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { createControl, createPicture, createShape, type ObjectSpec } from '../../src/objects/model'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'

function drawing(id: string, spec: ObjectSpec, box: { left: number; top: number; width: number; height: number }, extra: Record<string, unknown> = {}) {
  return { subUnitId: 's', drawingId: id, drawingType: 8, componentKey: 'sheet-object', data: { object: spec }, transform: { ...box, angle: 0 }, anchorType: '1', ...extra }
}

function sampleWorkbook(): IWorkbookData {
  const text = { ...createShape('roundRect', 'Rounded Rectangle 1').text!, text: 'Hello\nshape', bold: true }
  const objects = [
    drawing('rr', { ...createShape('roundRect', 'Rounded Rectangle 1'), text, shadow: true, fill: '#ff0000', fillTransparency: 0.25 }, { left: 300, top: 40, width: 150, height: 80 }),
    drawing('ar', { ...createShape('arrow', 'Arrow 1'), lineWidth: 2.25, dash: 'dash', flipV: true }, { left: 300, top: 150, width: 120, height: 40 }),
    drawing('tb', { ...createShape('textbox', 'TextBox 1'), text: { ...createShape('textbox', 't').text!, text: 'A text box' } }, { left: 480, top: 40, width: 160, height: 50 }, { anchorType: '0' }),
    drawing('el', createShape('elbow', 'Elbow Connector 1'), { left: 480, top: 120, width: 100, height: 60 }),
    drawing('st', createShape('star5', 'Star 1'), { left: 480, top: 200, width: 80, height: 80 }, { transform: { left: 480, top: 200, width: 80, height: 40, angle: 90 } }),
    drawing('cb', { ...createControl('checkbox', 'Check Box 1'), linkedCell: '$H$2', checked: 'checked' }, { left: 60, top: 260, width: 110, height: 22 }, { anchorType: '0' }),
    drawing('dd', { ...createControl('dropdown', 'Drop Down 1'), inputRange: '$A$2:$A$4', linkedCell: '$H$3', value: 2 }, { left: 60, top: 290, width: 130, height: 22 }, { anchorType: '0' }),
    drawing('sb', { ...createControl('scrollbar', 'Scroll Bar 1'), linkedCell: '$H$4', min: 0, max: 50, step: 2, page: 5, value: 10, horizontal: true }, { left: 60, top: 320, width: 160, height: 18 }, { anchorType: '0' }),
    drawing('gb', createControl('groupbox', 'Group Box 1'), { left: 260, top: 300, width: 180, height: 90 }, { anchorType: '0' }),
    drawing('o1', { ...createControl('option', 'Option Button 1'), linkedCell: '$H$5' }, { left: 270, top: 320, width: 110, height: 22 }, { anchorType: '0' }),
    drawing('o2', createControl('option', 'Option Button 2'), { left: 270, top: 350, width: 110, height: 22 }, { anchorType: '0' }),
    drawing('bt', { ...createControl('button', 'Button 1'), macro: 'Recalculate', label: 'Run' }, { left: 60, top: 360, width: 100, height: 30 }, { anchorType: '2' }),
    drawing('lp', createPicture('=Data!$A$1:$B$4', 'Picture 1'), { left: 600, top: 300, width: 176, height: 96 }),
  ]
  const data = Object.fromEntries(objects.map((o) => [o.drawingId, o]))
  const cellData = {
    0: { 0: { v: 'Fruit', t: 1 }, 1: { v: 'Qty', t: 1 } },
    1: { 0: { v: 'Apple', t: 1 }, 1: { v: 3, t: 2 } },
    2: { 0: { v: 'Pear', t: 1 }, 1: { v: 5, t: 2 } },
    3: { 0: { v: 'Plum', t: 1 }, 1: { v: 7, t: 2 } },
  }
  const notes = { s: { 0: { 0: { id: 'n1', row: 0, col: 0, width: 160, height: 80, note: 'A note', show: false } } } }
  return {
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'Data', cellData, defaultRowHeight: 20, defaultColumnWidth: 64 } },
    resources: [
      { name: RESOURCE, data: JSON.stringify({ s: { data, order: objects.map((o) => o.drawingId) } }) },
      { name: 'SHEET_NOTE_PLUGIN', data: JSON.stringify(notes) },
    ],
  } as unknown as IWorkbookData
}

describe('shapes, controls and linked pictures in .xlsx', () => {
  it('writes shapes, connectors and the camera picture into the drawing part', async () => {
    const report = new FileReport()
    const bytes = await exportWorkbook(sampleWorkbook(), report)
    const parts = await readParts(bytes)
    const drawingXml = await parts.text('xl/drawings/drawing1.xml')
    expect(drawingXml).toContain('<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Rounded Rectangle 1"/>')
    expect(drawingXml).toContain('<a:prstGeom prst="roundRect">')
    expect(drawingXml).toContain('<a:srgbClr val="FF0000"><a:alpha val="75000"/></a:srgbClr>')
    expect(drawingXml).toContain('<a:outerShdw')
    expect(drawingXml).toContain('<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="4" name="Arrow 1"/>')
    expect(drawingXml).toMatch(/<a:xfrm flipV="1">/)
    expect(drawingXml).toContain('<a:ln w="28575"><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:prstDash val="dash"/><a:tailEnd type="triangle"/></a:ln>')
    expect(drawingXml).toContain('<xdr:cNvSpPr txBox="1"/>')
    expect(drawingXml).toContain('prst="bentConnector3"')
    expect(drawingXml).toContain('<a:xfrm rot="5400000">')
    expect(drawingXml).toContain('<a14:cameraTool xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" cellRange="$A$1:$B$4" spid="_x0000_s12"/>')
    expect(drawingXml).toContain('<a:t>Hello</a:t>')
    // Controls: a hidden a14 shape per control pointing at its VML shape.
    expect(drawingXml.match(/<a14:compatExt spid="_x0000_s\d+"\/>/g)).toHaveLength(7)
    expect(drawingXml).toContain('<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><xdr:twoCellAnchor editAs="oneCell">')

    // One VML part shared by the note and the controls, ids in the sheet's block.
    const vml = parts.paths.filter((p) => p.endsWith('.vml'))
    expect(vml).toEqual(['xl/drawings/vmlDrawing1.vml'])
    const vmlText = await parts.text(vml[0])
    expect(vmlText).toContain('ObjectType="Note"')
    expect(vmlText).toContain('<v:shape id="_x0000_s1025" type="#_x0000_t202"')
    expect(vmlText).toContain('<v:shape id="_x0000_s1026" type="#_x0000_t201"')
    expect(vmlText).toContain('<x:ClientData ObjectType="Checkbox">')
    expect(vmlText).toContain('<x:FmlaLink>$H$2</x:FmlaLink>')
    expect(vmlText).toContain('<x:Checked>1</x:Checked>')
    expect(vmlText).toContain('<x:FmlaMacro>Recalculate</x:FmlaMacro>')
    expect(vmlText).toContain('<x:FirstButton/>')

    // ctrlProps and the sheet's <controls>.
    const props = parts.paths.filter((p) => p.startsWith('xl/ctrlProps/') && !p.endsWith('/'))
    expect(props).toHaveLength(7)
    const propTexts = await Promise.all(props.map((p) => parts.text(p)))
    expect(propTexts.some((t) => t.includes('objectType="CheckBox" checked="Checked" fmlaLink="$H$2" lockText="1" noThreeD="1"'))).toBe(true)
    expect(propTexts.some((t) => t.includes('objectType="Drop" dropLines="8" dropStyle="combo" dx="16" fmlaLink="$H$3" fmlaRange="$A$2:$A$4" noThreeD="1" sel="2" val="0"'))).toBe(true)
    expect(propTexts.some((t) => t.includes('objectType="Scroll" dx="16" fmlaLink="$H$4" horiz="1" inc="2" max="50" min="0" page="5" val="10"'))).toBe(true)
    expect(propTexts.filter((t) => t.includes('objectType="Radio"') && t.includes('fmlaLink="$H$5"'))).toHaveLength(2)
    const sheet = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheet.indexOf('<legacyDrawing')).toBeLessThan(sheet.indexOf('<controls>'))
    expect(sheet.indexOf('<drawing ')).toBeLessThan(sheet.indexOf('<legacyDrawing'))
    expect(sheet).toMatch(/<mc:AlternateContent xmlns:mc="[^"]+"><mc:Choice Requires="x14"><controls><mc:AlternateContent xmlns:mc="[^"]+"><mc:Choice Requires="x14"><control shapeId="1026" r:id="rId\d+" name="Check Box 1">/)
    expect(sheet).toContain('<anchor moveWithCells="1"><from><xdr:col>')
    expect(sheet).toContain('macro="Recalculate"')
    const types = await parts.text('[Content_Types].xml')
    expect(types).toContain('application/vnd.ms-excel.controlproperties+xml')
    const rels = await parts.text('xl/worksheets/_rels/sheet1.xml.rels')
    expect(rels.match(/relationships\/ctrlProp"/g)).toHaveLength(7)
    expect(report.items.filter((item) => item.severity === 'dropped')).toEqual([])
  })

  it('reads everything back as the same objects', async () => {
    const bytes = await exportWorkbook(sampleWorkbook())
    const book = await importBytes('objects.xlsx', bytes)
    const entry = book.resource<DrawingResource>(RESOURCE)![book.sheet('Data').id as string]
    const objects = entry.order.map((id) => entry.data[id])
    const specs = objects.map((o) => (o.data as { object: ObjectSpec }).object)
    const byName = (name: string) => specs.find((s) => s.name === name)!
    expect(specs.map((s) => s.name).sort()).toEqual([
      'Arrow 1', 'Button 1', 'Check Box 1', 'Drop Down 1', 'Elbow Connector 1', 'Group Box 1', 'Option Button 1', 'Option Button 2', 'Picture 1',
      'Rounded Rectangle 1', 'Scroll Bar 1', 'Star 1', 'TextBox 1',
    ])
    expect(byName('Rounded Rectangle 1')).toMatchObject({ kind: 'roundRect', fill: '#FF0000', fillTransparency: 0.25, shadow: true, text: { text: 'Hello\nshape', bold: true, align: 'center', vAlign: 'middle' } })
    expect(byName('Arrow 1')).toMatchObject({ kind: 'arrow', lineWidth: 2.25, dash: 'dash', flipV: true, tailEnd: 'triangle' })
    expect(byName('TextBox 1')).toMatchObject({ kind: 'textbox', text: { text: 'A text box' } })
    expect(byName('Elbow Connector 1')).toMatchObject({ kind: 'elbow' })
    expect(byName('Picture 1')).toMatchObject({ type: 'picture', formula: '=$A$1:$B$4' })
    expect(byName('Check Box 1')).toMatchObject({ kind: 'checkbox', linkedCell: '$H$2', checked: 'checked', label: 'Check Box 1' })
    expect(byName('Drop Down 1')).toMatchObject({ kind: 'dropdown', inputRange: '$A$2:$A$4', linkedCell: '$H$3', value: 2 })
    expect(byName('Scroll Bar 1')).toMatchObject({ kind: 'scrollbar', linkedCell: '$H$4', min: 0, max: 50, step: 2, page: 5, value: 10, horizontal: true })
    expect(byName('Option Button 2')).toMatchObject({ kind: 'option', linkedCell: '$H$5' })
    expect(byName('Button 1')).toMatchObject({ kind: 'button', label: 'Run', macro: 'Recalculate' })
    // Boxes and anchors come back (the turned star by its unrotated box).
    const star = objects.find((o) => (o.data as { object: ObjectSpec }).object.name === 'Star 1')!
    expect(star.transform).toMatchObject({ left: 480, top: 200, width: 80, height: 40, angle: 90 })
    const box = objects.find((o) => (o.data as { object: ObjectSpec }).object.name === 'TextBox 1')!
    expect(box).toMatchObject({ anchorType: '0', transform: { left: 480, top: 40, width: 160, height: 50 } })
    const check = objects.find((o) => (o.data as { object: ObjectSpec }).object.name === 'Check Box 1')!
    expect(check).toMatchObject({ anchorType: '0', transform: { left: 60, top: 260, width: 110, height: 22 } })
    const button = objects.find((o) => (o.data as { object: ObjectSpec }).object.name === 'Button 1')!
    expect(button.anchorType).toBe('2')
    // The note is still there next to the controls.
    expect(book.resource<Record<string, unknown>>('SHEET_NOTE_PLUGIN')).toBeTruthy()
    expect(book.report.items.filter((item) => item.severity === 'dropped')).toEqual([])
  })

  it('imports shapes and controls as Excel writes them', async () => {
    const book = await importBytes('excel.xlsx', await excelFile())
    const entry = book.resource<DrawingResource>(RESOURCE)![book.sheet('Sheet1').id as string]
    const specs = entry.order.map((id) => (entry.data[id].data as { object: ObjectSpec }).object)
    const byName = (name: string) => specs.find((s) => s.name === name)!
    // Style references give the colours (the theme's accent1 fill, a 50% shade outline, white text).
    expect(byName('Rectangle 1')).toMatchObject({ type: 'shape', kind: 'rect', fill: '#4F81BD', line: '#28415F', lineWidth: 1, text: { text: 'Styled', color: '#FFFFFF', align: 'center', vAlign: 'middle', size: 14 } })
    expect(byName('Straight Arrow Connector 3')).toMatchObject({ kind: 'arrow', tailEnd: 'triangle', line: '#4F81BD', lineWidth: 0.5 })
    expect(byName('Oval 5')).toMatchObject({ kind: 'ellipse' })
    expect(byName('Pentagon 6')).toMatchObject({ kind: 'rect', preset: 'pentagon' })
    expect(byName('Picture 2')).toMatchObject({ type: 'picture', formula: '=$A$1:$B$3' })
    expect(byName('Check Box 1')).toMatchObject({ type: 'control', kind: 'checkbox', label: 'Show totals', linkedCell: '$D$1', checked: 'checked' })
    expect(byName('Spinner 2')).toMatchObject({ kind: 'spinner', linkedCell: '$D$2', min: 1, max: 10, step: 1, value: 4 })
    // A control only in the VML (Excel 2007 style).
    expect(specs.find((s) => s.type === 'control' && s.kind === 'listbox')).toMatchObject({ inputRange: '$A$1:$A$3', linkedCell: '$D$3', value: 2 })
    // The group's two shapes, placed inside the group's box.
    const grouped = entry.order.map((id) => entry.data[id]).filter((d) => ['Group Rect', 'Group Oval'].includes((d.data as { object: ObjectSpec }).object.name))
    expect(grouped).toHaveLength(2)
    expect(grouped[1].transform!.left).toBeGreaterThan(grouped[0].transform!.left!)
    expect(book.report.items.some((item) => /ungrouped/.test(item.message))).toBe(true)
    expect(book.report.items.some((item) => /ActiveX/.test(item.message))).toBe(true)
  })
})

/** A workbook patched with parts written the way Excel 2016 writes them. */
async function excelFile(): Promise<Uint8Array> {
  const base = await exportWorkbook({
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'Sheet1', cellData: { 0: { 0: { v: 'a', t: 1 } }, 1: { 0: { v: 'b', t: 1 } }, 2: { 0: { v: 'c', t: 1 } } } } },
  } as unknown as IWorkbookData)
  const zip = await JSZip.loadAsync(base)
  const xdr = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  const anchor = (c1: number, r1: number, c2: number, r2: number, body: string, editAs = '') => `<xdr:twoCellAnchor${editAs}><xdr:from><xdr:col>${c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${body}<xdr:clientData/></xdr:twoCellAnchor>`
  const style = '<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>'
  const sp = (id: number, name: string, prst: string, extra = '') => `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1219200" cy="571500"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom></xdr:spPr>${style}${extra}</xdr:sp>`
  const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr ${xdr}>`
    + anchor(3, 1, 5, 4, sp(2, 'Rectangle 1', 'rect', '<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400"/><a:t>Styled</a:t></a:r></a:p></xdr:txBody>'))
    + anchor(3, 6, 6, 8, `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="4" name="Straight Arrow Connector 3"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="381000"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln><a:tailEnd type="triangle"/></a:ln></xdr:spPr><xdr:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></xdr:style></xdr:cxnSp>`)
    + anchor(7, 1, 9, 4, sp(6, 'Oval 5', 'ellipse'))
    + anchor(7, 6, 9, 9, sp(7, 'Pentagon 6', 'pentagon'))
    + anchor(10, 1, 14, 6, `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="10" name="Group 9"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="6096000" y="190500"/><a:ext cx="2438400" cy="952500"/><a:chOff x="6096000" y="190500"/><a:chExt cx="2438400" cy="952500"/></a:xfrm></xdr:grpSpPr>`
      + `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="11" name="Group Rect"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="6096000" y="190500"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>${style}</xdr:sp>`
      + `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="12" name="Group Oval"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="7581900" y="190500"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr>${style}</xdr:sp></xdr:grpSp>`)
    + anchor(0, 10, 2, 13, `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Picture 2"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/><a:extLst><a:ext uri="{84589F7E-364E-4c9e-8A38-B11213B215E9}"><a14:cameraTool xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" cellRange="$A$1:$B$3" spid="_x0000_s1030"/></a:ext></a:extLst></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr></xdr:pic>`, ' editAs="oneCell"')
    // Excel's hidden copy of a form control: must not become a shape.
    + `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">${anchor(5, 0, 7, 1, '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="1025" name="Check Box 1" hidden="1"><a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>', ' editAs="oneCell"')}</mc:Choice><mc:Fallback/></mc:AlternateContent>`
    + '</xdr:wsDr>'
  const vml = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>
 <v:shape id="_x0000_s1025" type="#_x0000_t201" style="position:absolute;margin-left:240pt;margin-top:0;width:96pt;height:15pt;z-index:1;mso-wrap-style:tight" filled="f" fillcolor="window [65]" stroked="f" strokecolor="windowText [64]" o:insetmode="auto"><v:path shadowok="t" strokeok="t" fillok="t"/><o:lock v:ext="edit" rotation="t"/><v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:left"><font face="Segoe UI" size="160" color="auto">Show totals</font></div></v:textbox><x:ClientData ObjectType="Checkbox"><x:Anchor>5, 0, 0, 0, 7, 0, 1, 0</x:Anchor><x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine><x:TextVAlign>Center</x:TextVAlign><x:FmlaLink>$D$1</x:FmlaLink><x:Checked>1</x:Checked><x:NoThreeD/></x:ClientData></v:shape>
 <v:shape id="_x0000_s1026" type="#_x0000_t201" style="position:absolute;width:20pt;height:30pt;z-index:2" stroked="f" strokecolor="windowText [64]" o:insetmode="auto"><x:ClientData ObjectType="Spin"><x:MoveWithCells/><x:Anchor>5, 0, 2, 0, 5, 30, 4, 0</x:Anchor><x:Val>4</x:Val><x:Min>1</x:Min><x:Max>10</x:Max><x:Inc>1</x:Inc><x:Page>10</x:Page><x:FmlaLink>$D$2</x:FmlaLink></x:ClientData></v:shape>
 <v:shape id="_x0000_s1027" type="#_x0000_t201" style="position:absolute;width:60pt;height:45pt;z-index:3" stroked="f" o:insetmode="auto"><x:ClientData ObjectType="List"><x:MoveWithCells/><x:Anchor>12, 0, 8, 0, 14, 0, 12, 0</x:Anchor><x:FmlaLink>$D$3</x:FmlaLink><x:FmlaRange>$A$1:$A$3</x:FmlaRange><x:Sel>2</x:Sel><x:SelType>Single</x:SelType><x:NoThreeD/></x:ClientData></v:shape>
</xml>`
  const ctrl = (attrs: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ${attrs}/>`
  zip.file('xl/drawings/drawing1.xml', drawingXml)
  zip.file('xl/drawings/_rels/drawing1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>')
  zip.file('xl/media/image1.png', Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8/5+hHgAHggJ/PchI7wAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0)))
  zip.file('xl/drawings/vmlDrawing1.vml', vml)
  zip.file('xl/ctrlProps/ctrlProp1.xml', ctrl('objectType="CheckBox" checked="Checked" fmlaLink="$D$1" lockText="1" noThreeD="1"'))
  zip.file('xl/ctrlProps/ctrlProp2.xml', ctrl('objectType="Spin" dx="22" fmlaLink="$D$2" max="10" min="1" page="10" val="4"'))
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
    + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>'
    + '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/>'
    + '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp2.xml"/>'
    + '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/control" Target="../activeX/activeX1.xml"/>'
    + '</Relationships>')
  const anchorXml = (c1: number, r1: number, c2: number, r2: number) => `<anchor moveWithCells="1"><from><xdr:col>${c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>${c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor>`
  const controls = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls>'
    + `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><control shapeId="1025" r:id="rId3" name="Check Box 1"><controlPr defaultSize="0" autoFill="0" autoLine="0" autoPict="0">${anchorXml(5, 0, 7, 1)}</controlPr></control></mc:Choice></mc:AlternateContent>`
    + `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><control shapeId="1026" r:id="rId4" name="Spinner 2"><controlPr defaultSize="0" autoPict="0">${anchorXml(5, 2, 6, 4)}</controlPr></control></mc:Choice></mc:AlternateContent>`
    + '<control shapeId="1028" r:id="rId5" name="CommandButton1"/>'
    + '</controls></mc:Choice></mc:AlternateContent>'
  let sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  sheet = sheet.replace(/<worksheet /, '<worksheet xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ')
  if (!/xmlns:r=/.test(sheet)) sheet = sheet.replace(/<worksheet /, '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')
  sheet = sheet.replace(/<\/worksheet>/, `<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>${controls}</worksheet>`)
  zip.file('xl/worksheets/sheet1.xml', sheet)
  let types = await zip.file('[Content_Types].xml')!.async('string')
  types = types.replace('</Types>', '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/ctrlProps/ctrlProp1.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/><Override PartName="/xl/ctrlProps/ctrlProp2.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/></Types>')
  if (!types.includes('Extension="png"')) types = types.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>')
  zip.file('[Content_Types].xml', types)
  return zip.generateAsync({ type: 'uint8array' })
}
