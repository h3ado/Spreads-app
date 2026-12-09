import { describe, expect, it } from 'vitest'
import { featuresOf, guessMap, matchRegion, normalizeRegion, regionIndex } from '../../src/charts/maps/regions'
import { buildOption } from '../../src/charts/options'
import { divergingRamp, mapPoints } from '../../src/charts/options/map'
import { emptyMessage, specOf, tableOf } from './helpers'

/** A hand-made stand-in for the Natural Earth files, with the same property names. */
const square = (x: number) => ({ type: 'Polygon', coordinates: [[[x, 0], [x + 1, 0], [x + 1, 1], [x, 1], [x, 0]]] })
const WORLD = {
  type: 'FeatureCollection',
  features: [
    { type: 'Feature', properties: { NAME: 'France', ISO_A2: 'FR', ISO_A3: 'FRA', ADMIN: 'France' }, geometry: square(0) },
    { type: 'Feature', properties: { NAME: 'Germany', ISO_A2: 'DE', ISO_A3: 'DEU' }, geometry: square(1) },
    { type: 'Feature', properties: { NAME: 'United States of America', ISO_A2: 'US', ISO_A3: 'USA' }, geometry: square(2) },
    { type: 'Feature', properties: { NAME: "Côte d'Ivoire", ISO_A2: 'CI', ISO_A3: 'CIV' }, geometry: square(3) },
    { type: 'Feature', properties: { NAME: 'Norway', ISO_A2: '-99', ISO_A3: '-99', ADM0_A3: 'NOR' }, geometry: square(4) },
  ],
}
const STATES = {
  type: 'FeatureCollection',
  features: [
    { type: 'Feature', properties: { name: 'California', postal: 'CA', iso_3166_2: 'US-CA' }, geometry: square(0) },
    { type: 'Feature', properties: { name: 'Texas', postal: 'TX', iso_3166_2: 'US-TX' }, geometry: square(1) },
  ],
}

describe('map regions', () => {
  const world = regionIndex(featuresOf(WORLD), 'world')
  it('matches names, ISO codes and common aliases', () => {
    expect(matchRegion('france', world)).toBe('France')
    expect(matchRegion('DEU', world)).toBe('Germany')
    expect(matchRegion('de', world)).toBe('Germany')
    expect(matchRegion('USA', world)).toBe('United States of America')
    expect(matchRegion('United States', world)).toBe('United States of America')
    expect(matchRegion('Cote d’Ivoire', world)).toBe("Côte d'Ivoire")
    expect(matchRegion('Ivory Coast', world)).toBe("Côte d'Ivoire")
    // Natural Earth leaves ISO codes as -99 for a few countries; ADM0_A3 still matches.
    expect(matchRegion('NOR', world)).toBe('Norway')
    expect(matchRegion('-99', world)).toBeNull()
    expect(matchRegion('Atlantis', world)).toBeNull()
    expect(normalizeRegion('  The Gambia ')).toBe('gambia')
  })
  it('matches state names and postal codes, and guesses the map from the labels', () => {
    const states = regionIndex(featuresOf(STATES), 'us')
    expect(matchRegion('ca', states)).toBe('California')
    expect(matchRegion('Texas', states)).toBe('Texas')
    expect(matchRegion('US-TX', states)).toBe('Texas')
    expect(guessMap(['CA', 'Texas', 'NY'])).toBe('us')
    expect(guessMap(['France', 'Germany', 'CA'])).toBe('world')
  })
})

describe('map chart', () => {
  const table = tableOf([['Country', 'GDP'], ['France', 3], ['DEU', 4.5], ['Atlantis', 1], ['USA', 27]])
  const regions = regionIndex(featuresOf(WORLD), 'world')
  it('shades matched regions on a sequential scale and lists the rest', () => {
    const option = buildOption(specOf('map', 'world'), table, { width: 480, height: 300, regions })
    const series = option.series[0] as unknown as { type: string; map: string; data: Array<{ name: string; value: number }>; unmatched: string[] }
    expect(series).toMatchObject({ type: 'map', map: 'world' })
    expect(series.data.map((d) => [d.name, d.value])).toEqual([['France', 3], ['Germany', 4.5], ['United States of America', 27]])
    expect(series.unmatched).toEqual(['Atlantis'])
    expect(option.visualMap).toMatchObject({ min: 3, max: 27 })
    expect(mapPoints(specOf('map'), table, regions)).toHaveLength(4)
  })
  it('centres a diverging scale on its midpoint', () => {
    const changes = tableOf([['Country', 'Change'], ['France', -2], ['Germany', 6]])
    const option = buildOption(specOf('map', 'world', { options: { mapScale: 'diverging', mapMid: 1 } as never }), changes, { width: 480, height: 300, regions })
    expect(option.visualMap).toMatchObject({ min: -4, max: 6 })
    expect((option.visualMap as { inRange: { color: string[] } }).inRange.color).toEqual(divergingRamp())
    expect(divergingRamp()[3]).toBe('#efefef')
  })
  it('says what is missing', () => {
    expect(emptyMessage(buildOption(specOf('map', 'world'), table))).toMatch(/Loading the map/)
    expect(emptyMessage(buildOption(specOf('map', 'world'), table, { width: 480, height: 300, mapError: 'not installed' }))).toBe('not installed')
    expect(emptyMessage(buildOption(specOf('map', 'us'), table, { width: 480, height: 300, regions: regionIndex(featuresOf(STATES), 'us') }))).toMatch(/US state/)
  })
})
