/**
 * The one place ECharts is imported. Only the chart types, components and the
 * canvas renderer the app uses are registered, so the rest of the library is
 * left out of the bundle. This module is reached only through the lazy charts
 * chunk.
 */
import {
  BarChart, BoxplotChart, CandlestickChart, CustomChart, FunnelChart, GaugeChart, HeatmapChart, LineChart, PieChart,
  RadarChart, ScatterChart, SunburstChart, TreemapChart,
} from 'echarts/charts'
import {
  AxisPointerComponent, GridComponent, LegendComponent, LegendScrollComponent, RadarComponent, TitleComponent,
  TooltipComponent, VisualMapComponent,
} from 'echarts/components'
import * as echarts from 'echarts/core'
import { LabelLayout } from 'echarts/features'
import { CanvasRenderer } from 'echarts/renderers'

echarts.use([
  BarChart, BoxplotChart, CandlestickChart, CustomChart, FunnelChart, GaugeChart, HeatmapChart, LineChart, PieChart,
  RadarChart, ScatterChart, SunburstChart, TreemapChart,
  AxisPointerComponent, GridComponent, LegendComponent, LegendScrollComponent, RadarComponent, TitleComponent,
  TooltipComponent, VisualMapComponent,
  LabelLayout,
  CanvasRenderer,
])

export type EChart = echarts.EChartsType
export { echarts }
