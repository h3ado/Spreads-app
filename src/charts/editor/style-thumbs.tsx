/**
 * Small pictures of chart styles for the style gallery and the style editor's
 * preview, drawn with plain SVG in the style's own colours (no chart library, so a
 * gallery of a dozen styles costs nothing to draw).
 */
import { CHART_FONTS, type ChartStyleValues } from '../styles/model'

const dash = (values: ChartStyleValues) => (values.gridStyle === 'dashed' ? '2 2' : undefined)

/** A mini chart: title bar, gridlines, two series of bars, a line, and an up and a down bar. */
export function StyleThumb({ values }: { values: ChartStyleValues }) {
  const bars = [[14, 20], [10, 16], [18, 12]]
  const radius = Math.min(values.barRadius / 2, 2)
  const line = [[9, 24], [21, 18], [33, 21], [45, 11]]
  return (
    <svg viewBox="0 0 64 40" width="64" height="40" aria-hidden="true" focusable="false">
      <rect x="0.5" y="0.5" width="63" height="39" rx="2" fill={values.background} stroke={values.border ? values.gridColor : 'none'} />
      {values.plotFill && <rect x="5" y="9" width="54" height="26" fill={values.plotFill} />}
      <rect x="5" y="3.5" width="22" height={Math.max(2, values.titleSize / 6)} rx="1" fill={values.title} opacity={values.titleWeight === 'bold' ? 1 : 0.7} />
      {values.gridStyle !== 'none' && [14, 22, 30].map((y) => (
        <line key={y} x1="5" x2="59" y1={y} y2={y} stroke={values.gridColor} strokeWidth="0.8" strokeDasharray={dash(values)} />
      ))}
      {values.axisLine && <line x1="5" x2="59" y1="35" y2="35" stroke={values.text} strokeWidth="0.8" opacity="0.7" />}
      {bars.map(([a, b], i) => (
        <g key={i}>
          <rect x={7 + i * 13} y={35 - a} width="4.5" height={a} rx={radius} fill={values.palette[0]} />
          <rect x={12 + i * 13} y={35 - b} width="4.5" height={b} rx={radius} fill={values.palette[1]} />
        </g>
      ))}
      <rect x="48" y="15" width="4" height="20" fill={values.up} />
      <rect x="54" y="22" width="4" height="13" fill={values.down} />
      <polyline points={line.map((p) => p.join(',')).join(' ')} fill="none" stroke={values.palette[2]} strokeWidth={Math.max(0.8, values.lineWidth / 1.5)} strokeLinejoin="round" />
      {values.markers && line.map(([x, y]) => <circle key={x} cx={x} cy={y} r="1.6" fill={values.palette[2]} />)}
    </svg>
  )
}

/** The style editor's live preview: a larger sample chart with a title, labels and a legend. */
export function StylePreview({ values, name }: { values: ChartStyleValues; name: string }) {
  const font = CHART_FONTS[values.font]?.css
  const width = 300
  const height = 180
  const legend = values.legend
  const top = 12 + values.titleSize + (legend === 'top' ? 18 : 6)
  const right = legend === 'right' ? 78 : 14
  const bottom = height - (legend === 'bottom' ? 40 : 24)
  const left = 34
  const plotW = width - left - right
  const groups = [[0.55, 0.8, 0.35], [0.7, 0.45, 0.6], [0.9, 0.65, 0.5], [0.6, 0.75, 0.85]]
  const series = Math.min(3, values.palette.length)
  const slot = plotW / groups.length
  const barW = Math.min(14, (slot * 0.7) / series)
  const r = Math.min(values.barRadius, barW / 2)
  const y = (v: number) => bottom - v * (bottom - top)
  const linePoints = groups.map((g, i) => [left + slot * (i + 0.5), y(g[1] * 0.9 + 0.08)])
  const names = ['Sales', 'Costs', 'Tax']
  const legendItems = [
    ...values.palette.slice(0, series).map((color, i) => ({ color, label: names[i] })),
    { color: values.up, label: 'Up' },
    { color: values.down, label: 'Down' },
  ]
  return (
    <svg viewBox={`0 0 ${width} ${height}`} width={width} height={height} role="img" aria-label={`Preview of ${name || 'the style'}`} style={{ fontFamily: font }}>
      <rect x="0.5" y="0.5" width={width - 1} height={height - 1} rx="4" fill={values.background} stroke={values.border ? values.gridColor : 'none'} />
      {values.plotFill && <rect x={left} y={top} width={plotW} height={bottom - top} fill={values.plotFill} />}
      <text x="12" y={10 + values.titleSize} fill={values.title} fontSize={values.titleSize} fontWeight={values.titleWeight === 'bold' ? 600 : 400}>Quarterly sales</text>
      {values.gridStyle !== 'none' && [0.25, 0.5, 0.75, 1].map((v) => (
        <line key={v} x1={left} x2={left + plotW} y1={y(v)} y2={y(v)} stroke={values.gridColor} strokeDasharray={values.gridStyle === 'dashed' ? '4 3' : undefined} />
      ))}
      {[0, 0.5, 1].map((v) => (
        <text key={v} x={left - 6} y={y(v) + values.axisLabelSize / 3} fill={values.text} fontSize={values.axisLabelSize} textAnchor="end">{Math.round(v * 100)}</text>
      ))}
      {values.axisLine && <line x1={left} x2={left + plotW} y1={bottom} y2={bottom} stroke={values.text} opacity="0.6" />}
      {groups.map((g, i) => (
        <g key={i}>
          {g.slice(0, series).map((v, k) => {
            const x = left + slot * i + (slot - barW * series) / 2 + k * barW
            return <path key={k} d={roundTop(x + 1, y(v * 0.8), barW - 2, bottom - y(v * 0.8), r)} fill={values.palette[k]} />
          })}
          <text x={left + slot * (i + 0.5)} y={bottom + 4 + values.axisLabelSize} fill={values.text} fontSize={values.axisLabelSize} textAnchor="middle">Q{i + 1}</text>
        </g>
      ))}
      <polyline points={linePoints.map((p) => p.join(',')).join(' ')} fill="none" stroke={values.palette[3] ?? values.palette[0]} strokeWidth={values.lineWidth} strokeLinejoin="round" strokeLinecap="round" />
      {values.markers && linePoints.map(([x, yy]) => <circle key={x} cx={x} cy={yy} r={values.lineWidth + 1.5} fill={values.palette[3] ?? values.palette[0]} stroke={values.background} strokeWidth="1" />)}
      {legend !== 'none' && legendItems.map((item, i) => {
        const pos = legend === 'right'
          ? { x: width - right + 10, y: top + 8 + i * 16 }
          : { x: 12 + i * 56, y: legend === 'top' ? 18 + values.titleSize : height - 12 }
        return (
          <g key={i}>
            <rect x={pos.x} y={pos.y - 8} width="9" height="9" rx="2" fill={item.color} />
            <text x={pos.x + 13} y={pos.y} fill={values.text} fontSize="11">{item.label}</text>
          </g>
        )
      })}
    </svg>
  )
}

/** A bar with rounded top corners only. */
function roundTop(x: number, y: number, w: number, h: number, r: number): string {
  const rr = Math.max(0, Math.min(r, w / 2, h))
  return `M${x},${y + h}V${y + rr}Q${x},${y} ${x + rr},${y}H${x + w - rr}Q${x + w},${y} ${x + w},${y + rr}V${y + h}Z`
}
