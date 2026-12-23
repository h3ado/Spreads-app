import { describe, expect, it } from 'vitest'
import { rankItems } from '../../src/app/BarSearchList'

const items = [
  ['Wrap Text: Overflow', 'Home › Alignment › Wrap Text'], ['Wrap Text', 'Home › Alignment › Wrap Text'], ['Refresh PivotTable', 'Automate › PivotTable Analyze'],
  ['Freeze Panes', 'View › Display'], ['Clear All', 'Home › Editing › Clear'], ['Narrow', 'Page Layout › Page Setup › Margins'],
].map(([title, detail], i) => ({ id: String(i), title, detail }))
const titles = (query: string) => rankItems(items, query).map((item) => item.title)

describe("the title bar Search's ranking", () => {
  it('puts the plain command before its variants', () => expect(titles('wrap')).toEqual(['Wrap Text', 'Wrap Text: Overflow']))
  it('does not pad the list with letters found here and there', () => expect(titles('freeze')).toEqual(['Freeze Panes']))
  it('finds a command by its menu', () => expect(titles('margins narrow')).toEqual(['Narrow']))
  it('forgives a missing letter when nothing else matches', () => expect(titles('frez')).toEqual(['Freeze Panes']))
})
