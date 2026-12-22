/**
 * Lists behind Excel's ribbon menus of pass 2 (chart families, WordArt styles, equations, function
 * categories), shared by the menu items (./menus.ts) and what they do (./actions.ts). Not in start-up.
 */
/** Insert › Charts: the entries of each family dropdown, [type, subtype, name]. */
export const CHART_FAMILIES: Record<string, { title: string; tooltip: string; icon: string; entries: Array<[type: string, subtype: string, label: string]> }> = {
  'xl.chart.column': { title: 'Column or Bar', tooltip: 'Insert a column or bar chart', icon: 'xl-chart-column-icon', entries: [
    ['column', 'clustered', 'Clustered Column'], ['column', 'stacked', 'Stacked Column'], ['column', 'percent', '100% Stacked Column'],
    ['bar', 'clustered', 'Clustered Bar'], ['bar', 'stacked', 'Stacked Bar'], ['bar', 'percent', '100% Stacked Bar'],
  ] },
  'xl.chart.hierarchy': { title: 'Hierarchy', tooltip: 'Insert a treemap or sunburst chart', icon: 'xl-chart-hierarchy-icon', entries: [['treemap', 'default', 'Treemap'], ['sunburst', 'default', 'Sunburst']] },
  'xl.chart.waterfall': { title: 'Waterfall, Funnel or Stock', tooltip: 'Insert a waterfall, funnel or stock chart', icon: 'xl-chart-waterfall-icon', entries: [
    ['waterfall', 'default', 'Waterfall'], ['funnel', 'default', 'Funnel'],
    ['stock', 'hlc', 'Stock: High-Low-Close'], ['stock', 'ohlc', 'Stock: Open-High-Low-Close'], ['stock', 'vhlc', 'Stock: Volume-High-Low-Close'], ['stock', 'vohlc', 'Stock: Volume-Open-High-Low-Close'],
  ] },
  'xl.chart.line': { title: 'Line or Area', tooltip: 'Insert a line or area chart', icon: 'xl-chart-line-icon', entries: [
    ['line', 'plain', 'Line'], ['line', 'markers', 'Line with Markers'], ['line', 'smooth', 'Smooth Line'], ['line', 'stacked', 'Stacked Line'], ['line', 'step', 'Step Line'],
    ['area', 'plain', 'Area'], ['area', 'stacked', 'Stacked Area'], ['area', 'percent', '100% Stacked Area'],
  ] },
  'xl.chart.statistical': { title: 'Statistical', tooltip: 'Insert a histogram, Pareto, box and whisker or heatmap chart', icon: 'xl-chart-statistical-icon', entries: [
    ['histogram', 'histogram', 'Histogram'], ['histogram', 'pareto', 'Pareto'], ['boxplot', 'default', 'Box and Whisker'], ['heatmap', 'default', 'Heatmap'],
  ] },
  'xl.chart.combo': { title: 'Combo', tooltip: 'Insert a combo chart: columns and a line', icon: 'xl-chart-combo-icon', entries: [['combo', 'default', 'Clustered Column and Line']] },
  'xl.chart.pie': { title: 'Pie or Doughnut', tooltip: 'Insert a pie, doughnut or gauge chart', icon: 'xl-chart-pie-icon', entries: [['pie', 'pie', 'Pie'], ['pie', 'doughnut', 'Doughnut'], ['gauge', 'default', 'Gauge']] },
  'xl.chart.scatter': { title: 'X Y (Scatter) or Bubble', tooltip: 'Insert a scatter or bubble chart', icon: 'xl-chart-scatter-icon', entries: [
    ['scatter', 'markers', 'Scatter'], ['scatter', 'lines', 'Scatter with Straight Lines'], ['bubble', 'default', 'Bubble'],
  ] },
  'xl.chart.map': { title: 'Map or Radar', tooltip: 'Insert a filled map or a radar chart', icon: 'xl-chart-map-icon', entries: [
    ['map', 'world', 'Filled Map (Countries)'], ['map', 'us', 'Filled Map (US States)'], ['radar', 'line', 'Radar'], ['radar', 'filled', 'Filled Radar'],
  ] },
}

/** Insert › WordArt: large styled text in a box with no fill or outline. */
export const WORDART: ReadonlyArray<{ key: string; label: string; font: string; color: string; bold: boolean; italic: boolean }> = [
  { key: 'blue', label: 'Fill: Blue, Bold', font: 'Arial', color: '#1f5fbf', bold: true, italic: false },
  { key: 'orange', label: 'Fill: Orange, Bold', font: 'Arial', color: '#d9601a', bold: true, italic: false },
  { key: 'green', label: 'Fill: Green, Italic', font: 'Georgia', color: '#1a7f37', bold: true, italic: true },
  { key: 'black', label: 'Fill: Black, Serif', font: 'Georgia', color: '#1f2329', bold: false, italic: false },
  { key: 'grey', label: 'Fill: Grey, Light', font: 'Arial', color: '#7a7f87', bold: false, italic: false },
  { key: 'purple', label: 'Fill: Purple, Bold Italic', font: 'Arial', color: '#7030a0', bold: true, italic: true },
]
export const WORDART_TEXT = 'Your text here'

/** Insert › Equation: common equations as plain Unicode maths, in a text box. */
export const EQUATIONS: ReadonlyArray<[key: string, label: string, text: string]> = [
  ['circle', 'Area of Circle', 'A = πr²'],
  ['binomial', 'Binomial Theorem', '(x + a)ⁿ = Σₖ₌₀ⁿ (n k) xᵏ aⁿ⁻ᵏ'],
  ['expansion', 'Expansion of a Sum', '(1 + x)ⁿ = 1 + nx/1! + n(n − 1)x²/2! + …'],
  ['fourier', 'Fourier Series', 'f(x) = a₀ + Σₙ₌₁^∞ (aₙ cos(nπx/L) + bₙ sin(nπx/L))'],
  ['pythagoras', 'Pythagorean Theorem', 'a² + b² = c²'],
  ['quadratic', 'Quadratic Formula', 'x = (−b ± √(b² − 4ac)) / 2a'],
  ['taylor', 'Taylor Expansion', 'eˣ = 1 + x/1! + x²/2! + x³/3! + …, −∞ < x < ∞'],
  ['trig', 'Trig Identity', 'sin α ± sin β = 2 sin ½(α ± β) cos ½(α ∓ β)'],
]

/** Formulas › More Functions: the categories (Univer's FunctionType) not on the ribbon themselves. */
export const MORE_CATEGORIES: ReadonlyArray<[key: string, label: string, type: number]> = [
  ['statistical', 'Statistical', 3], ['engineering', 'Engineering', 9], ['information', 'Information', 8], ['database', 'Database', 5],
  ['compatibility', 'Compatibility', 11], ['web', 'Web', 12], ['cube', 'Cube', 10],
]

