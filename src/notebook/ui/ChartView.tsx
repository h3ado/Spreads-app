/**
 * A chart block drawn with ECharts (lazy chunk). Redrawn when the block's
 * result changes (its source cells or spec) or its width changes.
 */
import { useEffect, useRef, useState } from 'react'
import type { ChartSpec } from '../../charts/model'
import { echarts, type EChart } from '../../charts/render/echarts'
import { chartOption } from '../controller'

export function ChartView({ unitId, spec, data, height, label }: { unitId: string; spec: ChartSpec; data: string; height: number; label: string }) {
  const element = useRef<HTMLDivElement>(null)
  const [chart, setChart] = useState<EChart | null>(null)
  const [width, setWidth] = useState(0)

  useEffect(() => {
    const host = element.current
    if (!host) return
    const instance = echarts.init(host, null, { renderer: 'canvas', devicePixelRatio: Math.min(2, window.devicePixelRatio || 1) })
    setChart(instance)
    const observer = new ResizeObserver(() => {
      setWidth(host.clientWidth)
      instance.resize()
    })
    observer.observe(host)
    setWidth(host.clientWidth)
    return () => {
      observer.disconnect()
      instance.dispose()
      setChart(null)
    }
  }, [])

  useEffect(() => {
    if (!chart || !width) return
    chart.setOption({ ...chartOption(unitId, spec, width, height), animation: false }, { notMerge: true, lazyUpdate: true })
  }, [chart, unitId, spec, data, width, height])

  return <div ref={element} className="nb-chart" style={{ height }} role="img" aria-label={label} />
}
