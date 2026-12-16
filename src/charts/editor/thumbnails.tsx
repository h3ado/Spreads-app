/** Small drawings of each chart variant for the type gallery. Pure SVG, no chart library. */
import type { ReactNode } from 'react'
import type { ChartType } from '../model'

const A = '#257de0'
const B = '#f47230'
const C = '#00b894'
const GREY = '#b4b9c1'
const RED = '#ec4647'

const W = 44
const H = 30

function bars(groups: number[][], stacked: boolean, horizontal: boolean): ReactNode[] {
  const colors = [A, B, C]
  const out: ReactNode[] = []
  const slot = (horizontal ? H - 4 : W - 6) / groups.length
  groups.forEach((values, g) => {
    const size = stacked ? slot * 0.55 : (slot * 0.8) / values.length
    let offset = 0
    values.forEach((value, i) => {
      const along = 3 + g * slot + (stacked ? slot * 0.22 : slot * 0.1 + i * size)
      const length = value
      const rect = horizontal
        ? { x: 3 + (stacked ? offset : 0), y: along - 1, width: length, height: size - 0.6 }
        : { x: along, y: H - 3 - length - (stacked ? offset : 0), width: size - 0.6, height: length }
      out.push(<rect key={`${g}-${i}`} {...rect} rx={0.6} fill={colors[i]} />)
      offset += length
    })
  })
  return out
}

const line = (points: string, color: string, extra: Record<string, unknown> = {}) => (
  <polyline key={points} points={points} fill="none" stroke={color} strokeWidth={1.6} strokeLinecap="round" strokeLinejoin="round" {...extra} />
)

const dots = (points: Array<[number, number]>, color: string, r = 1.6) =>
  points.map(([x, y]) => <circle key={`${color}-${x}-${y}`} cx={x} cy={y} r={r} fill={color} />)

function arc(cx: number, cy: number, r: number, from: number, to: number, color: string, inner = 0): ReactNode {
  const point = (angle: number, radius: number) => `${cx + radius * Math.sin(angle)} ${cy - radius * Math.cos(angle)}`
  const large = to - from > Math.PI ? 1 : 0
  const d = inner
    ? `M${point(from, r)} A${r} ${r} 0 ${large} 1 ${point(to, r)} L${point(to, inner)} A${inner} ${inner} 0 ${large} 0 ${point(from, inner)} Z`
    : `M${cx} ${cy} L${point(from, r)} A${r} ${r} 0 ${large} 1 ${point(to, r)} Z`
  return <path key={`${from}-${r}`} d={d} fill={color} stroke="#fff" strokeWidth={0.8} />
}

function draw(type: ChartType, subtype: string): ReactNode {
  const tau = Math.PI * 2
  switch (type) {
    case 'column':
    case 'bar': {
      const horizontal = type === 'bar'
      const k = horizontal ? 1.5 : 1
      if (subtype === 'clustered') return bars([[10 * k, 16 * k], [14 * k, 8 * k], [20 * k, 13 * k]], false, horizontal)
      if (subtype === 'stacked') return bars([[8 * k, 6 * k], [12 * k, 9 * k], [7 * k, 5 * k]], true, horizontal)
      return bars([[14 * k, 10 * k], [9 * k, 15 * k], [17 * k, 7 * k]], true, horizontal)
    }
    case 'line':
      if (subtype === 'markers') return [line('4,22 14,12 24,17 40,6', A), ...dots([[4, 22], [14, 12], [24, 17], [40, 6]], A, 2)]
      if (subtype === 'smooth') return <path d="M4 22 C12 4, 18 26, 26 14 S36 6, 40 8" fill="none" stroke={A} strokeWidth={1.6} strokeLinecap="round" />
      if (subtype === 'stacked') return [line('4,24 14,19 24,21 40,15', A), line('4,16 14,10 24,12 40,5', B)]
      if (subtype === 'step') return line('4,22 14,22 14,13 26,13 26,18 34,18 34,7 40,7', A)
      return [line('4,22 14,12 24,17 40,6', A), line('4,26 14,22 24,24 40,16', B)]
    case 'area':
      if (subtype === 'plain') return [<polygon key="a" points="4,27 4,18 14,10 26,15 40,6 40,27" fill={A} opacity={0.3} />, line('4,18 14,10 26,15 40,6', A)]
      if (subtype === 'stacked') return [<polygon key="b" points="4,27 4,12 14,7 26,10 40,4 40,27" fill={B} opacity={0.75} />, <polygon key="a" points="4,27 4,20 14,15 26,19 40,13 40,27" fill={A} />]
      return [<rect key="b" x={4} y={3} width={36} height={24} fill={B} opacity={0.75} />, <polygon key="a" points="4,27 4,17 14,12 26,18 40,10 40,27" fill={A} />]
    case 'pie': {
      const inner = subtype === 'doughnut' ? 6 : 0
      return [arc(22, 15, 12, 0, tau * 0.42, A, inner), arc(22, 15, 12, tau * 0.42, tau * 0.72, B, inner), arc(22, 15, 12, tau * 0.72, tau, C, inner)]
    }
    case 'scatter': {
      const points: Array<[number, number]> = [[7, 22], [13, 17], [19, 19], [25, 11], [31, 13], [38, 6]]
      return subtype === 'lines' ? [line(points.map((p) => p.join(',')).join(' '), A), ...dots(points, A)] : dots(points, A, 2)
    }
    case 'bubble':
      return [<circle key="a" cx={12} cy={19} r={5} fill={A} opacity={0.7} />, <circle key="b" cx={25} cy={12} r={8} fill={B} opacity={0.7} />, <circle key="c" cx={37} cy={21} r={3.5} fill={C} opacity={0.7} />]
    case 'radar':
      return [
        <polygon key="g" points="22,3 35,11 31,26 13,26 9,11" fill="none" stroke={GREY} strokeWidth={0.8} />,
        <polygon key="a" points="22,7 31,12 27,22 15,24 13,12" fill={subtype === 'filled' ? A : 'none'} fillOpacity={0.3} stroke={A} strokeWidth={1.5} strokeLinejoin="round" />,
      ]
    case 'stock': {
      const candle = (x: number, high: number, low: number, top: number, bottom: number, color: string) => (
        <g key={x}>
          <line x1={x} y1={high} x2={x} y2={low} stroke={color} strokeWidth={1.2} />
          {subtype === 'hlc' || subtype === 'vhlc'
            ? <line x1={x} y1={bottom} x2={x + 3} y2={bottom} stroke={color} strokeWidth={1.4} />
            : <rect x={x - 2.5} y={top} width={5} height={bottom - top} fill={color} />}
        </g>
      )
      const volume = subtype === 'vhlc' || subtype === 'vohlc'
        ? [[8, 4], [18, 7], [28, 3], [38, 5]].map(([x, h]) => <rect key={`v${x}`} x={x - 3} y={30 - h} width={6} height={h} fill={GREY} opacity={0.6} />)
        : []
      return [...volume, candle(8, 6, 22, 10, 18, A), candle(18, 9, 26, 13, 22, RED), candle(28, 4, 18, 7, 14, A), candle(38, 8, 20, 11, 17, RED)]
    }
    case 'waterfall':
      return [
        <rect key="1" x={4} y={15} width={6} height={12} fill={GREY} />,
        <rect key="2" x={13} y={9} width={6} height={6} fill={A} />,
        <rect key="3" x={22} y={9} width={6} height={9} fill={RED} />,
        <rect key="4" x={31} y={12} width={6} height={6} fill={A} />,
      ]
    case 'funnel':
      return [
        <polygon key="1" points="5,4 39,4 35,11 9,11" fill="#0f4a96" />,
        <polygon key="2" points="10,12.5 34,12.5 30,19 14,19" fill="#257de0" />,
        <polygon key="3" points="15,20.5 29,20.5 26,27 18,27" fill="#84b9f3" />,
      ]
    case 'treemap':
      return [
        <rect key="1" x={4} y={4} width={20} height={22} fill={A} />,
        <rect key="2" x={25.5} y={4} width={14.5} height={12} fill={B} />,
        <rect key="3" x={25.5} y={17.5} width={8} height={8.5} fill={C} />,
        <rect key="4" x={35} y={17.5} width={5} height={8.5} fill={GREY} />,
      ]
    case 'sunburst':
      return [
        arc(22, 15, 6.5, 0, tau * 0.5, A, 2.5), arc(22, 15, 6.5, tau * 0.5, tau, B, 2.5),
        arc(22, 15, 12, 0, tau * 0.3, '#84b9f3', 7.5), arc(22, 15, 12, tau * 0.3, tau * 0.5, '#b6d5f8', 7.5), arc(22, 15, 12, tau * 0.5, tau * 0.8, '#f8aa83', 7.5),
      ]
    case 'histogram':
      if (subtype === 'pareto') {
        return [
          ...[18, 12, 8, 5, 3].map((h, i) => <rect key={i} x={4 + i * 7.4} y={27 - h} width={6.4} height={h} fill={A} />),
          line('7,16 14.5,10 22,7 29.5,5 37,4', B),
        ]
      }
      return [4, 10, 19, 23, 14, 6].map((h, i) => <rect key={i} x={4 + i * 6.1} y={27 - h} width={5.5} height={h} fill={A} />)
    case 'boxplot': {
      const box = (x: number, top: number, q3: number, median: number, q1: number, bottom: number, color: string) => (
        <g key={x} stroke={color} strokeWidth={1.2} fill="none">
          <line x1={x} y1={top} x2={x} y2={q3} />
          <line x1={x} y1={q1} x2={x} y2={bottom} />
          <rect x={x - 4} y={q3} width={8} height={q1 - q3} fill={color} fillOpacity={0.2} />
          <line x1={x - 4} y1={median} x2={x + 4} y2={median} />
        </g>
      )
      return [box(11, 5, 10, 14, 20, 26, A), box(26, 8, 13, 16, 19, 24, B), <circle key="o" cx={38} cy={7} r={1.5} fill={B} />]
    }
    case 'combo':
      return [...bars([[9], [15], [11], [18]], false, false), line('7,14 16,8 25,12 36,5', B)]
    case 'heatmap': {
      const shades = ['#cce3fd', '#84b9f3', '#257de0', '#0f4a96', '#519ced', '#b6d5f8', '#1757ac', '#9dc8f7', '#338ced', '#cce3fd', '#6aabf1', '#0e3d7e']
      return shades.map((fill, i) => <rect key={i} x={4 + (i % 4) * 9.2} y={4 + Math.floor(i / 4) * 7.6} width={8.4} height={6.8} fill={fill} />)
    }
    case 'gauge':
      return [
        <path key="t" d="M8 24 A14 14 0 0 1 36 24" fill="none" stroke="#cce3fd" strokeWidth={4} strokeLinecap="round" />,
        <path key="v" d="M8 24 A14 14 0 0 1 29 11.9" fill="none" stroke={A} strokeWidth={4} strokeLinecap="round" />,
      ]
    case 'map': {
      // A few shaded regions: a stylised continent block (world) or a grid of states (US).
      const shades = ['#cce3fd', '#84b9f3', '#257de0', '#0f4a96', '#519ced', '#b6d5f8']
      if (subtype === 'us') return shades.map((fill, i) => <rect key={i} x={6 + (i % 3) * 11} y={6 + Math.floor(i / 3) * 10} width={10} height={9} rx={1} fill={fill} />)
      return [
        <path key="a" d="M5 8 L14 6 L17 12 L12 20 L7 16 Z" fill={shades[2]} />,
        <path key="b" d="M19 6 L30 5 L35 11 L28 14 L21 12 Z" fill={shades[1]} />,
        <path key="c" d="M22 15 L29 16 L27 25 L21 23 Z" fill={shades[3]} />,
        <path key="d" d="M31 18 L38 19 L37 24 L32 24 Z" fill={shades[4]} />,
      ]
    }
    default:
      return null
  }
}

export function Thumbnail({ type, subtype }: { type: ChartType; subtype: string }) {
  return (
    <svg viewBox={`0 0 ${W} ${H}`} width={W} height={H} aria-hidden="true" focusable="false">
      {draw(type, subtype)}
    </svg>
  )
}
