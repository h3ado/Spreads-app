/**
 * The chart style (cs:chartStyle) and colour style (cs:colorStyle) parts Excel 2013+
 * writes next to every chart part (xl/charts/styleN.xml, colorsN.xml). They describe
 * the look the Format pane starts from. Every element of CT_ChartStyle is written in
 * schema order with Excel's default references.
 */

const CS = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

/** One style entry: line, fill, effect and font references, then optional shape properties. */
function entry(name: string, options: { line?: number; fill?: number; font?: 'minor' | 'major'; color?: string; extra?: string } = {}): string {
  const color = `<a:schemeClr val="${options.color ?? 'tx1'}"/>`
  return `<cs:${name}><cs:lnRef idx="${options.line ?? 0}"/><cs:fillRef idx="${options.fill ?? 0}"/><cs:effectRef idx="0"/><cs:fontRef idx="${options.font ?? 'minor'}">${color}</cs:fontRef>${options.extra ?? ''}</cs:${name}>`
}

const TEXT = '<cs:defRPr sz="900"/>'
const GRID = '<cs:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></cs:spPr>'

export function chartStyleXml(id: number): string {
  const body = [
    entry('axisTitle', { extra: '<cs:defRPr sz="1000"/>' }),
    entry('categoryAxis', { extra: TEXT }),
    entry('chartArea', { extra: '<cs:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="25000"/><a:lumOff val="75000"/></a:schemeClr></a:solidFill></a:ln></cs:spPr><cs:defRPr sz="1000"/>' }),
    entry('dataLabel', { extra: TEXT }),
    entry('dataLabelCallout', { extra: TEXT }),
    entry('dataPoint', { fill: 1, color: 'phClr' }),
    entry('dataPoint3D', { fill: 1, color: 'phClr' }),
    entry('dataPointLine', { line: 0, color: 'phClr' }),
    entry('dataPointMarker', { color: 'phClr' }),
    '<cs:dataPointMarkerLayout symbol="circle" size="5"/>',
    entry('dataPointWireframe', { color: 'phClr' }),
    entry('dataTable', { extra: TEXT }),
    entry('downBar', { color: 'dk1' }),
    entry('dropLine'),
    entry('errorBar'),
    entry('floor'),
    entry('gridlineMajor', { extra: GRID }),
    entry('gridlineMinor', { extra: GRID }),
    entry('hiLoLine'),
    entry('leaderLine'),
    entry('legend', { extra: TEXT }),
    entry('plotArea'),
    entry('plotArea3D'),
    entry('seriesAxis', { extra: TEXT }),
    entry('seriesLine'),
    entry('title', { extra: '<cs:defRPr sz="1400"/>' }),
    entry('trendline', { color: 'phClr' }),
    entry('trendlineLabel', { extra: TEXT }),
    entry('upBar', { color: 'lt1' }),
    entry('valueAxis', { extra: TEXT }),
    entry('wall'),
  ].join('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cs:chartStyle xmlns:cs="${CS}" xmlns:a="${A}" id="${id}">${body}</cs:chartStyle>`
}

export function chartColorsXml(): string {
  const accents = [1, 2, 3, 4, 5, 6].map((n) => `<a:schemeClr val="accent${n}"/>`).join('')
  const variations = ['', '<a:lumMod val="60000"/>', '<a:lumMod val="80000"/><a:lumOff val="20000"/>', '<a:lumMod val="80000"/>', '<a:lumMod val="60000"/><a:lumOff val="40000"/>', '<a:lumMod val="50000"/>', '<a:lumMod val="70000"/><a:lumOff val="30000"/>', '<a:lumMod val="70000"/>', '<a:lumMod val="50000"/><a:lumOff val="50000"/>']
    .map((v) => `<cs:variation>${v}</cs:variation>`).join('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cs:colorStyle xmlns:cs="${CS}" xmlns:a="${A}" meth="cycle" id="10">${accents}${variations}</cs:colorStyle>`
}
