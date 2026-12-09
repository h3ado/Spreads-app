#!/usr/bin/env node
/**
 * Fetches the map outlines used by map charts and writes them, simplified, to
 * public/maps/ so the app serves them itself (no map service at run time):
 *
 *   public/maps/world.json  Natural Earth 1:110m Admin 0 – Countries
 *   public/maps/us.json     Natural Earth 1:110m Admin 1 – States, provinces (US only)
 *
 * Source: https://www.naturalearthdata.com (GeoJSON copies in the
 * nvkelso/natural-earth-vector repository). Natural Earth is in the public
 * domain ("No permission is needed to use Natural Earth"), so the files can be
 * shipped with the app. Only the region name and codes are kept, and
 * coordinates are rounded to 0.01° (about 1 km), which is finer than the 1:110m
 * outlines themselves.
 *
 * Run once (and commit the two files): node scripts/fetch-map-data.mjs
 */
import { mkdir, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..')
const OUT = join(ROOT, 'public', 'maps')
const BASE = 'https://raw.githubusercontent.com/nvkelso/natural-earth-vector/v5.1.2/geojson/'

const round = (value) => Math.round(value * 100) / 100

function roundCoordinates(coordinates) {
  if (typeof coordinates[0] === 'number') return [round(coordinates[0]), round(coordinates[1])]
  const next = coordinates.map(roundCoordinates)
  // Rounding can leave repeated points; drop them (keeping rings closed).
  if (Array.isArray(next[0]) && typeof next[0][0] === 'number') {
    return next.filter((point, i) => i === 0 || i === next.length - 1 || point[0] !== next[i - 1][0] || point[1] !== next[i - 1][1])
  }
  return next
}

function slim(collection, keep, filter = () => true) {
  return {
    type: 'FeatureCollection',
    features: collection.features.filter(filter).map((feature) => ({
      type: 'Feature',
      properties: Object.fromEntries(keep.map((key) => [key, feature.properties[key]]).filter(([, value]) => value !== undefined && value !== null)),
      geometry: { type: feature.geometry.type, coordinates: roundCoordinates(feature.geometry.coordinates) },
    })),
  }
}

async function get(name) {
  const response = await fetch(BASE + name)
  if (!response.ok) throw new Error(`${name}: HTTP ${response.status}`)
  return response.json()
}

const world = slim(await get('ne_110m_admin_0_countries.geojson'), ['NAME', 'ADMIN', 'NAME_LONG', 'ISO_A2', 'ISO_A3', 'ISO_A2_EH', 'ISO_A3_EH', 'ADM0_A3'])
// ECharts looks regions up by `name`.
for (const feature of world.features) feature.properties.name = feature.properties.NAME
const states = slim(await get('ne_110m_admin_1_states_provinces.geojson'), ['name', 'postal', 'iso_3166_2'], (f) => f.properties.iso_a2 === 'US')

await mkdir(OUT, { recursive: true })
for (const [file, data] of [['world.json', world], ['us.json', states]]) {
  const text = JSON.stringify(data)
  await writeFile(join(OUT, file), text)
  console.log(`public/maps/${file}: ${data.features.length} regions, ${(text.length / 1024).toFixed(0)} KB`)
}
