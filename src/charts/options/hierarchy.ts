/** Treemap and sunburst: a hierarchy read from the leading text columns, sized by the first number column. */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import {
  baseOption, type ChartOption, DEFAULT_ENV, emptyOption, type Env, frame, inkOn, mix, paletteColor, seriesName,
  THEME, tooltipBase, tooltipRow, tooltipTitle, valueFormat, visibleSeries,
} from './common'

export interface TreeNode {
  name: string
  value: number
  children?: TreeNode[]
  itemStyle?: { color: string }
  label?: { color: string }
  /** Names from the root down to this node. */
  path?: string[]
}

/**
 * Builds the tree. Each row is a leaf under the labels of its text columns
 * (outermost first); rows that repeat a full path are added together. Only
 * positive values take up area. A parent's value is the sum of its children.
 */
export function buildTree(spec: ChartSpec, table: ChartTable): TreeNode[] {
  const source = visibleSeries(spec, table)[0]
  if (!source) return []
  const levels = table.levels.length ? table.levels.map((level) => level.values) : [table.categories]
  const roots: TreeNode[] = []
  for (let r = 0; r < table.rowCount; r++) {
    const value = source.values[r]
    if (value === null || value <= 0) continue
    let siblings = roots
    const path: string[] = []
    levels.forEach((labels, depth) => {
      const name = labels[r] || '(blank)'
      path.push(name)
      let node = siblings.find((candidate) => candidate.name === name)
      if (!node) {
        node = { name, value: 0, path: [...path] }
        siblings.push(node)
      }
      node.value += value
      if (depth < levels.length - 1) {
        node.children ??= []
        siblings = node.children
      }
    })
  }
  // Each top-level branch takes a palette slot; deeper levels are lighter steps of their branch.
  const paint = (node: TreeNode, color: string, depth: number) => {
    const shade = depth === 0 ? color : mix(color, 255, Math.min(0.6, depth * 0.28))
    node.itemStyle = { color: shade }
    node.label = { color: inkOn(shade) }
    node.children?.forEach((child) => paint(child, color, depth + 1))
  }
  roots.forEach((root, i) => paint(root, paletteColor(spec.palette, i), 0))
  return roots
}

export function buildHierarchy(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const source = visibleSeries(spec, table)[0]
  const tree = buildTree(spec, table)
  if (!source || !tree.length) return emptyOption('This chart needs a column of labels and a column of positive numbers.')

  const format = valueFormat(spec, source)
  const total = tree.reduce((sum, node) => sum + node.value, 0)
  const nested = tree.some((node) => node.children?.length)
  const { title, box } = frame(spec, table, [], false, env)
  const tooltip = {
    ...tooltipBase('item'),
    formatter: (item: { name: string; value: number; color: string; data?: TreeNode; treePathInfo?: Array<{ name: string }> }) => {
      const path = item.data?.path ?? [item.name]
      if (!item.name || typeof item.value !== 'number') return ''
      return tooltipTitle(path.slice(0, -1).join(' › '))
        + tooltipRow(item.color, item.name, `${formatValue(item.value, format)} (${formatValue((item.value / total) * 100, '0.#')}%)`)
    },
  }
  const labelText = (item: { name: string; value: number }) =>
    (spec.dataLabels ? `${item.name}\n${formatValue(item.value, format)}` : item.name)

  if (spec.type === 'sunburst') {
    const plotWidth = env.width - box.left - box.right
    const plotHeight = env.height - box.top - box.bottom
    const radius = Math.max(30, Math.min(plotWidth, plotHeight) / 2)
    return {
      ...baseOption(table),
      title,
      tooltip,
      series: [{
        type: 'sunburst',
        name: seriesName(spec, source),
        data: tree,
        center: [Math.round(box.left + plotWidth / 2), Math.round(box.top + plotHeight / 2)],
        radius: [Math.round(radius * (nested ? 0.18 : 0.42)), Math.round(radius)],
        sort: 'desc',
        nodeClick: false,
        // Rings and wedges are parted by a gap of surface.
        itemStyle: { borderColor: THEME.surface, borderWidth: 2 },
        label: {
          rotate: 'radial',
          fontSize: 11,
          fontFamily: THEME.font,
          // A wedge too thin for its name carries no label; the tooltip still names it.
          minAngle: 8,
          overflow: 'truncate',
          formatter: labelText,
        },
        emphasis: { focus: 'ancestor' },
      }],
    }
  }

  return {
    ...baseOption(table),
    title,
    tooltip,
    series: [{
      type: 'treemap',
      name: seriesName(spec, source),
      data: tree,
      ...box,
      roam: false,
      nodeClick: false,
      breadcrumb: { show: false },
      sort: 'desc',
      // Tiles are parted by gaps of surface; a tile too small for its name stays unlabelled.
      itemStyle: { borderColor: THEME.surface, borderWidth: 0, gapWidth: 2 },
      label: { show: true, fontSize: 12, fontFamily: THEME.font, overflow: 'truncate', formatter: labelText },
      upperLabel: { show: nested, height: 20, fontSize: 11, fontWeight: 600, fontFamily: THEME.font, color: THEME.ink, overflow: 'truncate' },
      // The first level is the invisible root: it gets no caption of its own.
      levels: nested
        ? [
            { itemStyle: { gapWidth: 4, borderWidth: 0 }, upperLabel: { show: false } },
            { itemStyle: { gapWidth: 2, borderWidth: 2, borderColor: 'transparent' } },
            { itemStyle: { gapWidth: 1 } },
          ]
        : undefined,
    }],
  }
}
