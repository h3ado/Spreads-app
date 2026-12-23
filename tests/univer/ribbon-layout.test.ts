import { describe, expect, it } from 'vitest'
import {
  EXCEL_RIBBON,
  excelMenuConfig,
  FIELDS,
  groupCells,
  groupRows,
  ICON_ONLY_ALLOWED,
  largeWidth,
  PARKED_DOC_ITEMS,
  placeGroup,
  RIBBON_ROWS,
  RIBBON_DROPS,
  RIBBON_GROUP_MOVES,
  RIBBON_MOVES,
  NOT_AVAILABLE,
  TICK_BOXES,
  CHART_FAMILY_IDS,
  ribbonCss,
  shortTitles,
  splitTwoLines,
} from '../../src/univer/ribbon-layout'

const EXCEL_TABS = ['ribbon.start', 'ribbon.insert', 'ribbon.pageLayout', 'ribbon.formulas', 'ribbon.data', 'ribbon.review', 'ribbon.view']
const groups = EXCEL_RIBBON.flatMap((tab) => tab.groups.map((group) => ({ tab: tab.key, group })))
const cells = groups.flatMap(({ group }) => groupCells(group).map((cell) => ({ group: group.key, cell })))

describe('Excel ribbon layout table', () => {
  it('gives every button a size, and a short name unless it is a standard formatting icon or a field', () => {
    for (const { group, cell } of cells) {
      expect(['L', 'S', 'I'], `${group} ${cell.id}`).toContain(cell.size)
      if (cell.size === 'I') {
        expect(ICON_ONLY_ALLOWED.has(cell.id) || FIELDS.has(cell.id), `${cell.id} is icon-only but not a formatting icon or field`).toBe(true)
      } else {
        expect(cell.title?.trim(), `${group} ${cell.id} has no short name`).toBeTruthy()
        // Short: a large name wraps to two lines at most, a small one stays on one line.
        expect(cell.title!.length, `${cell.id}: "${cell.title}" is long`).toBeLessThanOrEqual(cell.size === 'L' ? 23 : 21)
      }
    }
  })

  it('lists every icon-only button it allows', () => {
    const iconOnly = new Set(cells.filter(({ cell }) => cell.size === 'I').map(({ cell }) => cell.id))
    for (const id of ICON_ONLY_ALLOWED) expect(iconOnly.has(id), id).toBe(true)
  })

  it('names large buttons on at most two lines', () => {
    for (const { cell } of cells.filter(({ cell }) => cell.size === 'L')) {
      const lines = splitTwoLines(cell.title!)
      expect(lines.length, cell.title).toBeLessThanOrEqual(2)
      expect(largeWidth(cell.title!)).toBeGreaterThanOrEqual(46)
    }
    expect(splitTwoLines('Get Data')).toEqual(['Get Data'])
    expect(splitTwoLines('Lookup & Reference')).toEqual(['Lookup &', 'Reference'])
    expect(splitTwoLines('What-If Analysis')).toEqual(['What-If', 'Analysis'])
  })

  it('gives each group a caption and a distinct order within its tab', () => {
    for (const tab of EXCEL_RIBBON) {
      const orders = tab.groups.map((g) => g.order)
      expect(new Set(orders).size, tab.key).toBe(orders.length)
      for (const g of tab.groups) expect(g.caption.trim(), g.key).toBeTruthy()
    }
    const keys = groups.map(({ group }) => group.key)
    expect(new Set(keys).size).toBe(keys.length)
  })

  it('places every button in its group without overlaps, within the rows', () => {
    for (const { group } of groups) {
      const taken = new Set<string>()
      const places = placeGroup(group)
      const ids = new Set(groupCells(group).map((c) => c.id))
      expect(places.size, group.key).toBe(ids.size)
      for (const [id, p] of places) {
        expect(p.row + p.rowSpan - 1, `${group.key} ${id}`).toBeLessThanOrEqual(groupRows(group))
        for (let r = p.row; r < p.row + p.rowSpan; r++) {
          for (let c = p.column; c < p.column + p.columnSpan; c++) {
            const at = `${r}:${c}`
            expect(taken.has(at), `${group.key}: ${id} overlaps at ${at}`).toBe(false)
            taken.add(at)
          }
        }
      }
      for (const col of group.columns ?? []) if (Array.isArray(col)) expect(col.length, group.key).toBeLessThanOrEqual(RIBBON_ROWS)
    }
  })

  it('a button listed in two groups (Univer keys overrides by id) has the same size and name in both', () => {
    const seen = new Map<string, { size: string; title?: string }>()
    for (const { cell } of cells) {
      const before = seen.get(cell.id)
      if (before) expect({ size: cell.size, title: cell.title }, cell.id).toEqual(before)
      else seen.set(cell.id, { size: cell.size, title: cell.title })
    }
  })
})

describe('re-homed buttons (Excel\'s arrangement)', () => {
  const inGroup = (key: string) => new Set(groupCells(groups.find(({ group }) => group.key === key)?.group ?? { key, caption: '', order: 0 }).map((cell) => cell.id))

  it('lists every moved button in the group it moves to, on that tab, and no longer in the one it left', () => {
    for (const [id, from, tab, to] of RIBBON_MOVES) {
      expect(groups.find(({ group }) => group.key === to)?.tab, `${id}: ${to}`).toBe(tab)
      expect(inGroup(to).has(id), `${id} in ${to}`).toBe(true)
      expect(inGroup(from).has(id), `${id} still in ${from}`).toBe(false)
    }
    expect(new Set(RIBBON_MOVES.map(([id, from]) => `${id}|${from}`)).size).toBe(RIBBON_MOVES.length)
  })

  it('lists no dropped button in the group it was dropped from', () => {
    for (const [id, from] of RIBBON_DROPS) expect(inGroup(from).has(id), `${id} in ${from}`).toBe(false)
  })

  it('orders the groups of the seven tabs as Excel does', () => {
    const captions = (key: string) => [...EXCEL_RIBBON.find((tab) => tab.key === key)!.groups].sort((a, b) => a.order - b.order).map((g) => g.caption)
    expect(captions('ribbon.start')).toEqual(['Clipboard', 'Font', 'Alignment', 'Number', 'Styles', 'Cells', 'Editing', 'Add-ins', 'Assistant'])
    expect(captions('ribbon.insert')).toEqual(['Tables', 'Forms', 'Illustrations', 'Charts', 'Sparklines', 'Filters', 'Links', 'Comments', 'Text', 'Symbols'])
    expect(captions('ribbon.pageLayout')).toEqual(['Themes', 'Page Setup', 'Scale to Fit', 'Gridlines', 'Headings'])
    expect(captions('ribbon.formulas')).toEqual(['Function Library', 'Defined Names', 'Formula Auditing', 'Calculation'])
    expect(captions('ribbon.data')).toEqual(['Get & Transform Data', 'Queries & Connections', 'Data Types', 'Sort & Filter', 'Data Tools', 'Forecast', 'Outline', 'Analyze'])
    expect(captions('ribbon.review')).toEqual(['Proofing', 'Accessibility', 'Comments', 'Protect', 'Read-Only', 'Ink'])
    expect(captions('ribbon.view')).toEqual(['Workbook Views', 'Show', 'Zoom', 'Window', 'Macros'])
  })

  it('moves whole groups of the app\'s own to its own tabs, where the table lists them', () => {
    for (const [group, from, tab] of RIBBON_GROUP_MOVES) {
      expect(groups.find((g) => g.group.key === group)?.tab, group).toBe(tab)
      expect(EXCEL_RIBBON.find((t) => t.key === from)!.groups.some((g) => g.key === group), `${group} still on ${from}`).toBe(false)
      expect(EXCEL_TABS).not.toContain(tab)
    }
  })

  it('keeps the seven Excel tabs to Excel\'s buttons: every button is Excel\'s own, an Excel name for an app command, or not available yet', () => {
    const missing = new Set(NOT_AVAILABLE.map(([id]) => id))
    const listed = new Set(cells.map(({ cell }) => cell.id))
    for (const id of missing) expect(listed.has(id), id).toBe(true)
    for (const id of TICK_BOXES) expect(listed.has(id), id).toBe(true)
    for (const id of CHART_FAMILY_IDS.flat()) expect(listed.has(id), id).toBe(true)
    // The app's own tools are on its own tabs, not on Excel's.
    const onExcel = new Set(groups.filter(({ tab }) => EXCEL_TABS.includes(tab)).flatMap(({ group }) => groupCells(group).map((cell) => cell.id)))
    for (const id of ['query.from-table', 'ai-assistant.audit-model', 'finance.model-check', 'dashboard.toggle-mode', 'notebook.toggle', 'suggestions.toggle', 'branches.new', 'history.open-cell', 'audit-trail.sign-off', 'collab.open-share', 'compare.open', 'checks.open-panel', 'sheets-formula-ui.operation.calculation-options', 'sheet.command.set-range-stroke', 'sheet.command.set-shrink-to-fit', 'sheet-data.open-panel', 'schedules.open', 'objects.menu.controls', 'sheet-data.menu.pivot-calc', 'data-validation.command.insert-quick-rule']) {
      expect(onExcel.has(id), `${id} is on an Excel tab`).toBe(false)
      expect(listed.has(id), `${id} is on no tab`).toBe(true)
    }
  })
})

describe('Excel ribbon menu config', () => {
  const config = excelMenuConfig()

  it('gives every listed button a valid Univer grid layout and its short name', () => {
    const titles = shortTitles()
    for (const { cell } of cells) {
      const layout = config[cell.id]?.gridLayout
      expect(layout, cell.id).toBeDefined()
      // Univer's grid has two rows; a large button spans both.
      expect(layout!.row + (layout!.rowSpan ?? 1) - 1).toBeLessThanOrEqual(2)
      expect(layout!.rowSpan, cell.id).toBe(cell.size === 'L' ? 2 : 1)
      expect(layout!.showLabel, cell.id).toBe(cell.size !== 'I')
      if (layout!.width !== undefined) expect(layout!.minWidth!).toBeLessThanOrEqual(layout!.width)
      if (titles.has(cell.id)) expect(config[cell.id].title).toBe(titles.get(cell.id))
    }
  })

  it('keeps Univer from moving buttons: one column per button within a group', () => {
    const firstGroup = new Map<string, string>()
    for (const { group, cell } of cells) if (!firstGroup.has(cell.id)) firstGroup.set(cell.id, group)
    for (const { group } of groups) {
      // Buttons whose layout comes from this group (a button listed earlier elsewhere keeps that one).
      const own = groupCells(group).filter((cell) => firstGroup.get(cell.id) === group.key)
      const columns = own.map((cell) => config[cell.id].gridLayout!.column)
      expect(new Set(columns).size, group.key).toBe(columns.length)
    }
  })

  it('orders the groups and parks the document editor buttons out of the way', () => {
    for (const { group } of groups) expect(config[group.key]).toEqual({ order: group.order })
    const maxColumn = Math.max(...cells.map(({ cell }) => config[cell.id].gridLayout!.column))
    for (const id of PARKED_DOC_ITEMS) {
      expect(config[id].gridLayout!.column, id).toBeGreaterThan(maxColumn)
      expect(config[id].gridLayout!.showLabel).toBe(false)
    }
  })
})

describe('Excel ribbon CSS', () => {
  const css = ribbonCss()

  it('captions every group and places every button', () => {
    for (const { group } of groups) {
      expect(css).toContain(`[data-group-key="${group.key}"]{--sa-group-caption:"${group.caption}"}`)
      for (const [id, p] of placeGroup(group)) {
        expect(css).toContain(`[data-group-key="${group.key}"]>[data-testid='ribbon-grid-group-grid']>div:has([data-u-command="${id}"]){grid-area:${p.row}/${p.column}/span ${p.rowSpan}/span ${p.columnSpan}!important}`)
      }
    }
  })

  it('gives two-row groups (Font, Alignment, Number) their row count', () => {
    expect(css).toContain(`[data-group-key="ribbon.start.format"]{--sa-group-rows:2;--sa-group-align:space-evenly}`)
    expect(css).not.toContain(`[data-group-key="ribbon.data.tools"]{--sa-group-rows`)
  })

  it('escapes quotes in captions', () => {
    const tabs = [{ key: 't', groups: [{ key: 'g"1', caption: 'A "quoted" \\ name', order: 0, columns: [] }] }]
    // (The first rule, for the tick boxes, does not depend on the table.)
    expect(ribbonCss(tabs).split('\n').slice(1).join('\n')).toBe([
      `[data-u-comp='ribbon-grid-group'][data-group-key="g\\"1"]{--sa-group-caption:"A \\"quoted\\" \\\\ name"}`,
      `[data-u-comp='ribbon-grid-group'][data-group-key="g\\"1"]>.sa-fit-button svg{color:var(--sa-ic-slate)}`,
    ].join('\n'))
  })

  it('colours only the large buttons, by their group\'s meaning', () => {
    const tabs = [{ key: 't', groups: [{ key: 'g', caption: 'Number', order: 0, columns: [{ id: 'cmd.big', size: 'L' }, [{ id: 'cmd.small', size: 'S' }]] }] }] as never
    const css = ribbonCss(tabs)
    expect(css).toContain(`:is([data-u-command="cmd.big"]) svg{color:var(--sa-ic-blue)}`)
    expect(css).not.toContain('cmd.small"]) svg')
    expect(css).toContain(`[data-u-comp='ribbon-grid-group'][data-group-key="g"]>.sa-fit-button svg{color:var(--sa-ic-blue)}`)
  })

  it('leaves groups the icon kit draws untinted, with 32 px large icons', () => {
    const tabs = [{ key: 't', groups: [{ key: 'g', caption: 'Number', order: 0, icon: 'group-number', columns: [{ id: 'cmd.big', size: 'L' }] }] }] as never
    const css = ribbonCss(tabs)
    expect(css).not.toContain('--sa-ic-')
    expect(excelMenuConfig(tabs)['cmd.big'].gridLayout?.iconSize).toBe(32)
    const start = ribbonCss().split('\n').filter((rule) => rule.includes('ribbon.start.') && rule.includes('--sa-ic-'))
    expect(start).toEqual([])
    expect(css).not.toContain('sa-fit-button svg')
  })
})

describe('ribbon groups added at run time (plugins)', () => {
  const group = { key: 'plugins.group.user_com_example_texttools.Plugins', tab: 'ribbon.plugins', caption: 'Plugins: Text tools', buttons: [
    { id: 'plugin.com.example.texttools.titleCase', shortName: 'Title Case' },
    { id: 'plugin.com.example.texttools.panel.wordcount', shortName: 'Word Count' },
  ] }

  it('gives plugin buttons a small size with their short name, in a tab of their own', async () => {
    const { ribbonTabs, setDynamicRibbonGroups, dynamicRibbonGroups, onDynamicRibbonChange, RIBBON_TAB_KEYS } = await import('../../src/univer/ribbon-layout')
    expect(RIBBON_TAB_KEYS.Plugins).toBe('ribbon.plugins')
    const tabs = ribbonTabs([group])
    const plugins = tabs.find((t) => t.key === 'ribbon.plugins')!
    expect(plugins.groups[0]).toMatchObject({ caption: 'Plugins: Text tools', columns: [[{ size: 'S', title: 'Title Case' }, { size: 'S', title: 'Word Count' }]] })
    const config = excelMenuConfig(tabs)
    expect(config['plugin.com.example.texttools.titleCase']).toMatchObject({ title: 'Title Case', gridLayout: { showLabel: true, rowSpan: 1 } })
    expect(ribbonCss(tabs)).toContain('--sa-group-caption:"Plugins: Text tools"')
    // The table itself is untouched; changes are announced.
    expect(EXCEL_RIBBON.some((t) => t.key === 'ribbon.plugins')).toBe(false)
    let calls = 0
    const off = onDynamicRibbonChange(() => calls++)
    setDynamicRibbonGroups('test', [group])
    setDynamicRibbonGroups('test', [group])
    expect(dynamicRibbonGroups()).toEqual([group])
    setDynamicRibbonGroups('test', [])
    off()
    expect(calls).toBe(2)
    expect(ribbonTabs()).toBe(EXCEL_RIBBON)
  })

  it('adds to an existing tab after its own groups, and cuts long captions', async () => {
    const { ribbonTabs, DYNAMIC_CAPTION_MAX } = await import('../../src/univer/ribbon-layout')
    const long = { ...group, tab: 'ribbon.data', caption: `Plugins: ${'A very long plugin name'.repeat(2)}` }
    const data = ribbonTabs([long]).find((t) => t.key === 'ribbon.data')!
    const added = data.groups[data.groups.length - 1]
    expect(added.caption.length).toBeLessThanOrEqual(DYNAMIC_CAPTION_MAX)
    expect(added.order).toBeGreaterThan(Math.max(...EXCEL_RIBBON.find((t) => t.key === 'ribbon.data')!.groups.map((g) => g.order)))
  })
})
