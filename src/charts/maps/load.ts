/**
 * Loads map outlines on demand. The GeoJSON files are served by the app itself
 * from `maps/<id>.json` (copied into `public/maps/` by
 * `scripts/fetch-map-data.mjs` from Natural Earth, public domain), so nothing is
 * fetched from another site at run time and nothing is in the initial bundle:
 * a map is requested the first time a map chart needs it.
 */
import { echarts } from '../render/echarts'
import { featuresOf, type MapId, regionIndex } from './regions'

export interface MapState {
  regions?: ReadonlyMap<string, string>
  error?: string
}

const states = new Map<MapId, MapState>()
const pending = new Map<MapId, Promise<MapState>>()

/** Registers outlines with ECharts and builds the region lookup. Also used by tests and custom maps. */
export function registerMapData(id: MapId, geojson: unknown): MapState {
  echarts.registerMap(id, geojson as Parameters<typeof echarts.registerMap>[1])
  const state: MapState = { regions: regionIndex(featuresOf(geojson), id) }
  states.set(id, state)
  return state
}

export function mapState(id: MapId): MapState | undefined {
  return states.get(id)
}

export function loadMap(id: MapId, fetcher: typeof fetch = fetch): Promise<MapState> {
  const known = states.get(id)
  if (known) return Promise.resolve(known)
  let request = pending.get(id)
  if (!request) {
    const base = (import.meta.env?.BASE_URL as string | undefined) ?? '/'
    request = fetcher(`${base}maps/${id}.json`)
      .then(async (response) => {
        if (!response.ok) throw new Error(String(response.status))
        return registerMapData(id, await response.json())
      })
      .catch(() => {
        const state: MapState = { error: 'The map outlines are not installed. Run `node scripts/fetch-map-data.mjs` to add them (Natural Earth, public domain).' }
        states.set(id, state)
        return state
      })
      .finally(() => pending.delete(id))
    pending.set(id, request)
  }
  return request
}
