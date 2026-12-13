import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { setLinkedEntities } from '../../src/linked/function'
import { countries, countryEntity, lookupCountry } from '../../src/linked/geo'
import { cellKey, LINKED_RESOURCE, type LinkedEntity } from '../../src/linked/model'
import { LinkedStore } from '../../src/linked/store'
import { wrapSequenceNodes } from '../../src/linked/lexer'
import { LexerTreeBuilder } from '@univerjs/engine-formula'
import { stockEntity, clearHit } from '../../src/linked/stocks'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

describe('geography lookup', () => {
  it('has about two hundred countries with unique codes and the fields filled in', () => {
    const all = countries()
    expect(all.length).toBeGreaterThanOrEqual(195)
    expect(new Set(all.map((c) => c.iso2)).size).toBe(all.length)
    expect(new Set(all.map((c) => c.iso3)).size).toBe(all.length)
    for (const country of all) {
      expect(country.iso2, country.name).toMatch(/^[A-Z]{2}$/)
      expect(country.iso3, country.name).toMatch(/^[A-Z]{3}$/)
      expect(country.capital, country.name).toBeTruthy()
      expect(country.population, country.name).toBeGreaterThan(0)
      expect(country.area, country.name).toBeGreaterThan(0)
      expect(country.currency, country.name).toMatch(/^[A-Z]{3}$/)
      expect(country.callingCode, country.name).toBeGreaterThan(0)
      expect(['Africa', 'Asia', 'Europe', 'North America', 'South America', 'Oceania']).toContain(country.continent)
    }
  })

  it('matches names, other names and codes', () => {
    const name = (text: string) => lookupCountry(text).match?.name ?? null
    expect(name('France')).toBe('France')
    expect(name('  france ')).toBe('France')
    expect(name('USA')).toBe('United States')
    expect(name('United States')).toBe('United States')
    expect(name('United States of America')).toBe('United States')
    expect(name('U.S.A.')).toBe('United States')
    expect(name('UK')).toBe('United Kingdom')
    expect(name('Great Britain')).toBe('United Kingdom')
    expect(name('Holland')).toBe('Netherlands')
    expect(name('The Netherlands')).toBe('Netherlands')
    expect(name('Ivory Coast')).toBe("Côte d'Ivoire")
    expect(name('Cote dIvoire')).toBe("Côte d'Ivoire")
    expect(name('St. Lucia')).toBe('Saint Lucia')
    expect(name('Turkey')).toBe('Türkiye')
    expect(name('Sao Tome and Principe')).toBe('São Tomé and Príncipe')
    expect(name('JP')).toBe('Japan')
    expect(name('DEU')).toBe('Germany')
    // Codes count only in capitals: "in" is not India.
    expect(name('in')).toBeNull()
  })

  it('offers near names for text it cannot match', () => {
    const typo = lookupCountry('Frnace')
    expect(typo.match).toBeNull()
    expect(typo.candidates.map((c) => c.name)).toContain('France')
    expect(lookupCountry('Guinea').match?.name).toBe('Guinea')
    const many = lookupCountry('Gui')
    expect(many.match).toBeNull()
    expect(many.candidates.map((c) => c.name)).toEqual(expect.arrayContaining(['Guinea', 'Guinea-Bissau', 'Equatorial Guinea', 'Papua New Guinea']))
    expect(lookupCountry('Atlantis').candidates).toEqual([])
  })

  it('makes entities that name their source', () => {
    const france = countryEntity(lookupCountry('France').match!, 1000)
    expect(france).toMatchObject({ type: 'geography', id: 'FRA', display: 'France', fetchedAt: 1000 })
    expect(france.fields['Capital/Major City']).toBe('Paris')
    expect(france.fields['Currency code']).toBe('EUR')
    expect(france.fields['Source']).toMatch(/approximate/)
    expect(france.asOf).toMatch(/2023/)
  })
})

describe('stocks helpers', () => {
  it('links clear matches only', () => {
    const hits = [
      { symbol: 'MSFT', name: 'Microsoft Corp', exchange: 'XNAS' },
      { symbol: 'MU', name: 'Micron Technology Inc', exchange: 'XNAS' },
    ]
    expect(clearHit('MSFT', hits)?.symbol).toBe('MSFT')
    expect(clearHit('XNAS:MU', hits)?.symbol).toBe('MU')
    expect(clearHit('Microsoft', hits)?.symbol).toBe('MSFT')
    expect(clearHit('microsoft corporation', hits)?.symbol).toBe('MSFT')
    expect(clearHit('Micro', hits)).toBeNull()
    expect(clearHit('Micro', [hits[1]])?.symbol).toBe('MU')
    expect(clearHit('Nothing', [])).toBeNull()
  })
})

describe('FIELDVALUE and dot syntax in the real engine', () => {
  let engine: HeadlessEngine | null = null
  afterEach(() => {
    engine?.dispose()
    engine = null
    setLinkedEntities({})
  })

  const workbook: Partial<IWorkbookData> = {
    id: 'book',
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'Sheet1', rowCount: 3000, columnCount: 60, cellData: { 0: { 0: { v: 'France', t: 1 } }, 1: { 0: { v: 'Japan', t: 1 } }, 2: { 0: { v: 'Microsoft Corp (XNAS:MSFT)', t: 1 } }, 3: { 0: { v: 'Plain text', t: 1 } } } },
      s2: { id: 's2', name: 'My Sheet', rowCount: 100, columnCount: 10, cellData: { 0: { 0: { v: 'Japan', t: 1 } } } },
    },
  }

  function open() {
    engine = createHeadlessEngine({ workbook })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    const store = new LinkedStore(injector)
    // As src/linked/index.ts does: the engine's copy follows the store.
    store.subscribe(() => setLinkedEntities(store.all()))
    const recalc = async () => {
      engine!.univerAPI.getFormula().executeCalculation()
      await engine!.univerAPI.getFormula().onCalculationResultApplied(5000)
    }
    return { store, recalc, injector }
  }

  const france = () => countryEntity(lookupCountry('France').match!, 1)
  const japan = () => countryEntity(lookupCountry('Japan').match!, 1)
  const msft = (price = 410.5): LinkedEntity => stockEntity({
    symbol: 'MSFT', name: 'Microsoft Corp', exchange: 'XNAS', currency: 'USD', price, change: 1.5, changePercent: 0.0037, marketCap: 3e12, volume: 2e7,
    high52: 450, low52: 300, pe: 35.2, open: 409, high: 412, low: 405, previousClose: 409, lastTradeTime: '2026-12-09T20:00:00Z',
  }, 1)

  it('reads fields of linked cells, with Excel-like errors otherwise', async () => {
    const { store, recalc } = open()
    store.set('book', 's1', { [cellKey(0, 0)]: france(), [cellKey(1, 0)]: japan(), [cellKey(2, 0)]: msft() })
    store.set('book', 's2', { [cellKey(0, 0)]: japan() })
    await recalc()
    const results = await engine!.evaluateAll([
      '=A1.Capital',
      '=A1.[Capital/Major City]',
      '=FIELDVALUE(A2,"Population")',
      '=A2.Population>100000000',
      '=A3.Price',
      '=A3.[52 week high]',
      '=A3.[Change (%)]',
      "='My Sheet'!A1.Capital",
      '=A1.Nonsense',
      '=A4.Population',
      '=B9.Population',
      '=FIELDVALUE("France","Capital")',
      '=A1.Price',
      '=IFERROR(A4.Population,"not linked")',
    ])
    expect(results).toEqual(['Paris', 'Paris', 124500000, true, 410.5, 450, 0.0037, 'Tokyo', '#VALUE!', '#VALUE!', '#VALUE!', '#VALUE!', '#VALUE!', 'not linked'])
  })

  it('spills a field of a range', async () => {
    const { store, recalc } = open()
    store.set('book', 's1', { [cellKey(0, 0)]: france(), [cellKey(1, 0)]: japan() })
    await recalc()
    expect(await engine!.evaluateArray('=A1:A2.Capital')).toEqual([['Paris'], ['Tokyo']])
    expect(await engine!.evaluate('=SUM(A1:A2.Population)')).toBe(68200000 + 124500000)
  })

  it('recalculates when an entity is refreshed, and a cell typed over is no longer linked', async () => {
    const { store, recalc } = open()
    store.set('book', 's1', { [cellKey(2, 0)]: msft(100) })
    await engine!.set({ C1: '=A3.Price*2' })
    await recalc()
    expect(engine!.get('C1')).toBe(200)
    store.set('book', 's1', { [cellKey(2, 0)]: msft(150) }, { undoable: false })
    await recalc()
    expect(engine!.get('C1')).toBe(300)
    await engine!.set({ A3: 'Something else' })
    await recalc()
    expect(engine!.get('C1')).toBe('#VALUE!')
  })

  it('changes the resource through undoable mutations that save with the workbook', async () => {
    const { store } = open()
    expect(store.set('book', 's1', { [cellKey(0, 0)]: france() })).toBe(true)
    // The same again changes nothing.
    expect(store.set('book', 's1', { [cellKey(0, 0)]: france() })).toBe(false)
    expect(store.set('book', 's1', { [cellKey(1, 0)]: japan() })).toBe(true)
    expect(Object.keys(store.sheet('book', 's1'))).toEqual(['0_0', '1_0'])
    await engine!.univerAPI.undo()
    expect(Object.keys(store.sheet('book', 's1'))).toEqual(['0_0'])
    await engine!.univerAPI.redo()
    expect(Object.keys(store.sheet('book', 's1'))).toEqual(['0_0', '1_0'])
    expect(store.set('book', 's1', { [cellKey(0, 0)]: null })).toBe(true)
    expect(Object.keys(store.sheet('book', 's1'))).toEqual(['1_0'])
    await engine!.univerAPI.undo()
    expect(store.entity('book', 's1', '0_0')?.display).toBe('France')

    // Saved in the snapshot and read back by a new workbook.
    const saved = engine!.snapshot()
    const resource = saved.resources?.find((r) => r.name === LINKED_RESOURCE)
    expect(resource).toBeTruthy()
    const state = JSON.parse(resource!.data)
    expect(state.sheets.s1['0_0']).toMatchObject({ type: 'geography', id: 'FRA', display: 'France' })
    engine!.dispose()
    engine = createHeadlessEngine({ workbook: { ...saved, id: 'book2' } })
    const injector2 = (engine.univerAPI as unknown as { _injector: Injector })._injector
    // A store created after the workbook missed its load; a fresh workbook loads into it.
    const store2 = new LinkedStore(injector2)
    engine.univerAPI.createWorkbook({ ...saved, id: 'book3' })
    expect(store2.entity('book3', 's1', '0_0')?.fields['Capital/Major City']).toBe('Paris')
  })

  it('moves the reference of dot syntax with copies and inserted rows', async () => {
    const { injector } = open()
    expect(wrapSequenceNodes(injector)).toBe(true)
    const lexer = injector.get(LexerTreeBuilder)
    expect(lexer.moveFormulaRefOffset('=A1.Capital', 0, 1)).toBe('=A2.Capital')
    expect(lexer.moveFormulaRefOffset('=A1.[52 week high]*B1+1.5', 1, 2)).toBe('=B3.[52 week high]*C3+1.5')
    expect(lexer.moveFormulaRefOffset("='My Sheet'!A1:A2.Price", 0, 3)).toBe("='My Sheet'!A4:A5.Price")
    expect(lexer.moveFormulaRefOffset('=STDEV.S(A1:A3)', 0, 1)).toBe('=STDEV.S(A2:A4)')
    await engine!.set({ C1: '=A1.Capital' })
    engine!.univerAPI.getActiveWorkbook()!.getActiveSheet().insertRowBefore(0)
    await new Promise((resolve) => setTimeout(resolve, 50))
    expect(engine!.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('C2').getFormula()).toBe('=A2.Capital')
  })
})
