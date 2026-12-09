/**
 * Matching spreadsheet labels to map regions: country names or ISO 3166 codes
 * (two- or three-letter) for the world map, state names or USPS codes for the
 * US map. Pure; the region list comes from the map's own GeoJSON features, so
 * any dataset with name and code properties works.
 */

export type MapId = 'world' | 'us'

export const MAP_LABELS: Record<MapId, string> = { world: 'Countries of the world', us: 'US states' }

export interface RegionFeature {
  /** The name ECharts knows the region by (the feature's `name` property). */
  name: string
  codes: string[]
}

/** Lower-case, without accents, punctuation or "the". */
export function normalizeRegion(label: string): string {
  return label
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .toLowerCase()
    .replace(/&/g, ' and ')
    .replace(/[.'’,()]/g, '')
    .replace(/\bthe\b/g, '')
    .replace(/\s+/g, ' ')
    .trim()
}

/** Common alternative names, normalised, pointing at the Natural Earth name. */
export const COUNTRY_ALIASES: Record<string, string> = {
  'usa': 'United States of America',
  'us': 'United States of America',
  'united states': 'United States of America',
  'america': 'United States of America',
  'uk': 'United Kingdom',
  'great britain': 'United Kingdom',
  'britain': 'United Kingdom',
  'england': 'United Kingdom',
  'russia': 'Russia',
  'russian federation': 'Russia',
  'south korea': 'South Korea',
  'korea republic of': 'South Korea',
  'republic of korea': 'South Korea',
  'north korea': 'North Korea',
  'czech republic': 'Czechia',
  'ivory coast': "Côte d'Ivoire",
  'cote divoire': "Côte d'Ivoire",
  'drc': 'Dem. Rep. Congo',
  'democratic republic of congo': 'Dem. Rep. Congo',
  'democratic republic of the congo': 'Dem. Rep. Congo',
  'congo kinshasa': 'Dem. Rep. Congo',
  'republic of congo': 'Congo',
  'congo brazzaville': 'Congo',
  'uae': 'United Arab Emirates',
  'holland': 'Netherlands',
  'burma': 'Myanmar',
  'swaziland': 'eSwatini',
  'eswatini': 'eSwatini',
  'macedonia': 'North Macedonia',
  'bosnia': 'Bosnia and Herz.',
  'bosnia and herzegovina': 'Bosnia and Herz.',
  'central african republic': 'Central African Rep.',
  'dominican republic': 'Dominican Rep.',
  'south sudan': 'S. Sudan',
  'equatorial guinea': 'Eq. Guinea',
  'solomon islands': 'Solomon Is.',
  'falkland islands': 'Falkland Is.',
  'western sahara': 'W. Sahara',
  'east timor': 'Timor-Leste',
  'vatican': 'Vatican',
  'turkiye': 'Turkey',
}

export const US_STATES: ReadonlyArray<[string, string]> = [
  ['AL', 'Alabama'], ['AK', 'Alaska'], ['AZ', 'Arizona'], ['AR', 'Arkansas'], ['CA', 'California'], ['CO', 'Colorado'],
  ['CT', 'Connecticut'], ['DE', 'Delaware'], ['DC', 'District of Columbia'], ['FL', 'Florida'], ['GA', 'Georgia'],
  ['HI', 'Hawaii'], ['ID', 'Idaho'], ['IL', 'Illinois'], ['IN', 'Indiana'], ['IA', 'Iowa'], ['KS', 'Kansas'],
  ['KY', 'Kentucky'], ['LA', 'Louisiana'], ['ME', 'Maine'], ['MD', 'Maryland'], ['MA', 'Massachusetts'], ['MI', 'Michigan'],
  ['MN', 'Minnesota'], ['MS', 'Mississippi'], ['MO', 'Missouri'], ['MT', 'Montana'], ['NE', 'Nebraska'], ['NV', 'Nevada'],
  ['NH', 'New Hampshire'], ['NJ', 'New Jersey'], ['NM', 'New Mexico'], ['NY', 'New York'], ['NC', 'North Carolina'],
  ['ND', 'North Dakota'], ['OH', 'Ohio'], ['OK', 'Oklahoma'], ['OR', 'Oregon'], ['PA', 'Pennsylvania'], ['RI', 'Rhode Island'],
  ['SC', 'South Carolina'], ['SD', 'South Dakota'], ['TN', 'Tennessee'], ['TX', 'Texas'], ['UT', 'Utah'], ['VT', 'Vermont'],
  ['VA', 'Virginia'], ['WA', 'Washington'], ['WV', 'West Virginia'], ['WI', 'Wisconsin'], ['WY', 'Wyoming'], ['PR', 'Puerto Rico'],
]

/** A lookup from every normalised name, code and alias to the region's map name. */
export function regionIndex(features: ReadonlyArray<RegionFeature>, map: MapId): Map<string, string> {
  const index = new Map<string, string>()
  const known = new Set(features.map((f) => f.name))
  for (const feature of features) {
    index.set(normalizeRegion(feature.name), feature.name)
    for (const code of feature.codes) if (code && code !== '-99') index.set(normalizeRegion(code), feature.name)
  }
  if (map === 'world') {
    for (const [alias, target] of Object.entries(COUNTRY_ALIASES)) {
      if (known.has(target) && !index.has(alias)) index.set(alias, target)
    }
  } else {
    for (const [code, name] of US_STATES) {
      if (known.has(name)) {
        index.set(normalizeRegion(code), name)
        index.set(normalizeRegion(name), name)
      }
    }
  }
  return index
}

export function matchRegion(label: string, index: ReadonlyMap<string, string>): string | null {
  return index.get(normalizeRegion(label)) ?? null
}

/** Region features of a GeoJSON FeatureCollection: `name`/`NAME` and ISO or postal codes. */
export function featuresOf(geojson: unknown): RegionFeature[] {
  const features = (geojson as { features?: Array<{ properties?: Record<string, unknown> }> })?.features ?? []
  return features.flatMap((feature) => {
    const p = feature.properties ?? {}
    const name = String(p.name ?? p.NAME ?? p.ADMIN ?? '')
    if (!name) return []
    const codes = ['iso_a2', 'ISO_A2', 'iso_a3', 'ISO_A3', 'ISO_A2_EH', 'ISO_A3_EH', 'ADM0_A3', 'postal', 'POSTAL', 'code', 'iso_3166_2', 'NAME_LONG', 'name_long', 'ADMIN', 'admin', 'FORMAL_EN']
      .map((key) => p[key])
      .filter((v): v is string => typeof v === 'string' && v !== '')
      // US-CA style codes: keep the state part too.
      .flatMap((code) => (/^[A-Z]{2}-[A-Z]{2}$/.test(code) ? [code, code.slice(3)] : [code]))
    return [{ name, codes }]
  })
}

/** Guesses the map from the labels: mostly US state names or codes is the US map. */
export function guessMap(labels: ReadonlyArray<string>): MapId {
  const states = new Set(US_STATES.flatMap(([code, name]) => [normalizeRegion(code), normalizeRegion(name)]))
  const present = labels.filter((l) => l.trim() !== '')
  const hits = present.filter((l) => states.has(normalizeRegion(l))).length
  return present.length > 0 && hits / present.length >= 0.6 ? 'us' : 'world'
}
