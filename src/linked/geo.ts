/**
 * The Geography data type: text in a cell to a country of the bundled table
 * (geo-data.ts), and a country to an entity. Offline; nothing is fetched.
 *
 * Matching ignores case, accents, punctuation and a leading "The"; each
 * country also answers to its other names ("USA", "UK", "Holland", "Ivory
 * Coast"...) and, typed in capitals, to its ISO 3166 two- and three-letter codes.
 * Anything else gets a list of near names for the Data Selector.
 *
 * Pure: no engine, no DOM. Lazy chunk (with the table).
 */
import { GEO_AS_OF, GEO_ROWS, GEO_SOURCE } from './geo-data'
import type { LinkedEntity } from './model'

export interface Country {
  iso2: string
  iso3: string
  name: string
  capital: string
  population: number
  area: number
  currency: string
  callingCode: number
  continent: string
  languages: string
  /** Nominal GDP in US dollars, or null when unknown. */
  gdp: number | null
  aliases: string[]
}

let table: Country[] | null = null
let index: Map<string, Country> | null = null

/** Lower case without accents, punctuation, "the" or the difference between "St." and "Saint". */
export function foldPlace(text: string): string {
  return text
    .normalize('NFKD')
    .replace(/[̀-ͯ]/g, '')
    .toLowerCase()
    .replace(/&/g, ' and ')
    .replace(/[’'`ʻ]/g, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .replace(/^the /, '')
    .replace(/\bst\b/g, 'saint')
}

export function countries(): Country[] {
  if (table) return table
  table = GEO_ROWS.split('\n').map((line) => {
    const [iso2, iso3, name, capital, population, area, currency, calling, continent, languages, gdp, aliases] = line.split('|')
    return {
      iso2, iso3, name, capital,
      population: Number(population),
      area: Number(area),
      currency,
      callingCode: Number(calling),
      continent,
      languages,
      gdp: gdp ? Math.round(Number(gdp) * 1e9) : null,
      aliases: aliases ? aliases.split(';') : [],
    }
  })
  index = new Map()
  for (const country of table) {
    for (const name of [country.name, ...country.aliases]) {
      const key = foldPlace(name)
      if (key && !index.has(key)) index.set(key, country)
    }
  }
  return table
}

export interface CountryLookup {
  match: Country | null
  /** Near names, best first (empty when there is a match). */
  candidates: Country[]
}

/** Edit distance with an early exit above `limit`. */
function distance(a: string, b: string, limit: number): number {
  if (Math.abs(a.length - b.length) > limit) return limit + 1
  let previous = Array.from({ length: b.length + 1 }, (_, i) => i)
  for (let i = 1; i <= a.length; i++) {
    const current = [i]
    let best = i
    for (let j = 1; j <= b.length; j++) {
      current[j] = Math.min(previous[j] + 1, current[j - 1] + 1, previous[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1))
      best = Math.min(best, current[j])
    }
    if (best > limit) return limit + 1
    previous = current
  }
  return previous[b.length]
}

/** The country a cell's text names, or near names when it names none exactly. */
export function lookupCountry(text: string): CountryLookup {
  const all = countries()
  const raw = text.trim()
  if (!raw) return { match: null, candidates: [] }
  if (/^[A-Z]{2,3}$/.test(raw)) {
    const coded = all.find((country) => country.iso2 === raw || country.iso3 === raw)
    if (coded) return { match: coded, candidates: [] }
  }
  const key = foldPlace(raw)
  const exact = index!.get(key)
  if (exact) return { match: exact, candidates: [] }
  if (key.length < 2) return { match: null, candidates: [] }
  const scored: Array<{ country: Country; score: number }> = []
  for (const country of all) {
    let score = Infinity
    for (const name of [country.name, ...country.aliases]) {
      const folded = foldPlace(name)
      if (folded.startsWith(key)) score = Math.min(score, 0 + folded.length / 100)
      else if (folded.split(' ').some((word) => word.startsWith(key))) score = Math.min(score, 1)
      else if (key.length >= 4 && folded.includes(key)) score = Math.min(score, 2)
      else if (key.length >= 4) {
        const d = distance(key, folded, 2)
        if (d <= 2) score = Math.min(score, 2 + d)
      }
    }
    if (score < Infinity) scored.push({ country, score })
  }
  scored.sort((a, b) => a.score - b.score || a.country.name.localeCompare(b.country.name))
  return { match: null, candidates: scored.slice(0, 8).map((entry) => entry.country) }
}

/** The entity a linked cell holds for a country. */
export function countryEntity(country: Country, now = Date.now()): LinkedEntity {
  return {
    type: 'geography',
    id: country.iso3,
    display: country.name,
    fields: {
      'Name': country.name,
      'Abbreviation': country.iso2,
      'ISO3': country.iso3,
      'Capital/Major City': country.capital,
      'Population': country.population,
      'Area': country.area,
      'Currency code': country.currency,
      'Calling code': country.callingCode,
      'Continent': country.continent,
      'Official language': country.languages,
      'GDP': country.gdp,
      'Source': GEO_SOURCE,
      'As of': GEO_AS_OF,
    },
    fetchedAt: now,
    source: GEO_SOURCE,
    asOf: GEO_AS_OF,
  }
}

/** The country an entity was made from (refreshing a Geography cell re-reads the table). */
export function countryById(id: string): Country | null {
  return countries().find((country) => country.iso3 === id) ?? null
}
