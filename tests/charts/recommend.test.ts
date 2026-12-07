import { describe, expect, it } from 'vitest'
import { recommendChart } from '../../src/charts/recommend'
import { REGIONS, tableOf } from './helpers'

describe('recommendChart', () => {
  it('suggests clustered columns for a label column and several number columns', () => {
    expect(recommendChart(tableOf(REGIONS))).toEqual({ type: 'column', subtype: 'clustered' })
  })

  it('suggests a line for dates and numbers', () => {
    const table = tableOf([['Date', 'Visits'], [45000, 10], [45001, 12], [45002, 9]], {}, { 0: 'yyyy-mm-dd' })
    expect(recommendChart(table)).toEqual({ type: 'line', subtype: 'plain' })
  })

  it('suggests a line for years and numbers', () => {
    expect(recommendChart(tableOf([['Year', 'Sales'], [2021, 10], [2022, 12], [2023, 9]]))).toEqual({ type: 'line', subtype: 'plain' })
  })

  it('suggests a scatter for two number columns and no labels', () => {
    expect(recommendChart(tableOf([['Height', 'Weight'], [1.6, 55], [1.7, 68], [1.82, 80], [1.75, 71]]))).toEqual({ type: 'scatter', subtype: 'markers' })
    expect(recommendChart(tableOf([[3, 5], [1, 6], [2, 7]]))).toEqual({ type: 'scatter', subtype: 'markers' })
  })

  it('suggests a pie for up to six positive parts', () => {
    const table = tableOf([['Browser', 'Share'], ['Chrome', 64], ['Safari', 19], ['Edge', 5], ['Firefox', 3]])
    expect(recommendChart(table)).toEqual({ type: 'pie', subtype: 'pie' })
    const six = tableOf([['k', 'v'], ['a', 1], ['b', 2], ['c', 3], ['d', 4], ['e', 5], ['f', 6]])
    expect(recommendChart(six).type).toBe('pie')
  })

  it('prefers columns when there are more than six parts', () => {
    const seven = tableOf([['k', 'v'], ['a', 1], ['b', 2], ['c', 3], ['d', 4], ['e', 5], ['f', 6], ['g', 7]])
    expect(recommendChart(seven)).toEqual({ type: 'column', subtype: 'clustered' })
  })

  it('prefers columns when a part is zero, negative or missing', () => {
    expect(recommendChart(tableOf([['k', 'v'], ['a', 5], ['b', -2], ['c', 3]])).type).toBe('column')
    expect(recommendChart(tableOf([['k', 'v'], ['a', 5], ['b', 0], ['c', 3]])).type).toBe('column')
    expect(recommendChart(tableOf([['k', 'v'], ['a', 5], ['b', null], ['c', 3]])).type).toBe('column')
  })

  it('recognises price columns by their headers', () => {
    const ohlc = tableOf([['Date', 'Open', 'High', 'Low', 'Close'], [45000, 10, 12, 9, 11], [45001, 11, 13, 10, 12]], {}, { 0: 'yyyy-mm-dd' })
    expect(recommendChart(ohlc)).toEqual({ type: 'stock', subtype: 'ohlc' })
    const hlc = tableOf([['Day', 'high', 'low', 'close'], ['Mon', 12, 9, 11], ['Tue', 13, 10, 12], ['Wed', 14, 11, 13], ['Thu', 12, 9, 10]])
    expect(recommendChart(hlc)).toEqual({ type: 'stock', subtype: 'hlc' })
  })

  it('falls back to columns', () => {
    expect(recommendChart(tableOf([[1, 2, 3], [4, 5, 6], [7, 8, 9]])).type).toBe('column')
    expect(recommendChart(tableOf([[5], [6], [7]])).type).toBe('column')
  })
})
