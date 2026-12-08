import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { PALETTES } from '../../src/charts/options/common'
import { buildTree, type TreeNode } from '../../src/charts/options/hierarchy'
import { emptyMessage, specOf, tableOf } from './helpers'

const sales = tableOf([
  ['Region', 'Country', 'Sales'],
  ['Europe', 'France', 30],
  [null, 'Spain', 20],
  ['Asia', 'Japan', 40],
  [null, 'India', 25],
  ['Europe', 'France', 5],
  ['Asia', 'Nowhere', 0],
])

describe('treemap and sunburst', () => {
  it('builds the hierarchy from the leading text columns and sums repeats', () => {
    const tree = buildTree(specOf('treemap'), sales)
    expect(tree.map((node) => [node.name, node.value])).toEqual([['Europe', 55], ['Asia', 65]])
    expect(tree[0].children?.map((node) => [node.name, node.value])).toEqual([['France', 35], ['Spain', 20]])
    // Rows without a positive value take no area.
    expect(tree[1].children?.map((node) => node.name)).toEqual(['Japan', 'India'])
    expect(tree[0].children?.[0].path).toEqual(['Europe', 'France'])
  })

  it('gives each top-level branch a palette slot and its children lighter steps', () => {
    const tree = buildTree(specOf('treemap'), sales)
    expect(tree.map((node) => node.itemStyle?.color)).toEqual(PALETTES.default.slice(0, 2))
    const child = tree[0].children?.[0].itemStyle?.color
    expect(child).not.toBe(tree[0].itemStyle?.color)
    expect(child).toMatch(/^#[0-9a-f]{6}$/)
  })

  it('makes a flat tree from a single label column', () => {
    const flat = tableOf([['Product', 'Units'], ['A', 5], ['B', 3], ['C', 2]])
    const tree = buildTree(specOf('treemap'), flat)
    expect(tree.map((node) => node.name)).toEqual(['A', 'B', 'C'])
    expect(tree.every((node) => node.children === undefined)).toBe(true)
  })

  it('emits a treemap series holding the tree', () => {
    const option = buildOption(specOf('treemap'), sales)
    expect(option.series).toHaveLength(1)
    expect(option.series[0].type).toBe('treemap')
    expect((option.series[0].data as TreeNode[]).map((node) => node.name)).toEqual(['Europe', 'Asia'])
    expect(option.series[0]).toMatchObject({ roam: false, nodeClick: false })
    expect(option.legend).toBeUndefined()
  })

  it('emits a sunburst series with one ring per level', () => {
    const option = buildOption(specOf('sunburst'), sales)
    expect(option.series[0].type).toBe('sunburst')
    const data = option.series[0].data as TreeNode[]
    expect(data[1].children).toHaveLength(2)
    const [inner, outer] = option.series[0].radius as number[]
    expect(inner).toBeGreaterThan(0)
    expect(outer).toBeGreaterThan(inner)
  })

  it('shows a message when there is nothing positive to size by', () => {
    expect(emptyMessage(buildOption(specOf('treemap'), tableOf([['k', 'v'], ['a', 0], ['b', -3]])))).toMatch(/positive/)
  })
})
