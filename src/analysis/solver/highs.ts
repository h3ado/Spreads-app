/**
 * Loads HiGHS (the LP/MIP solver compiled to WebAssembly) on first use. Both
 * the loader and the .wasm binary are separate chunks: the binary comes from
 * this app's own origin through Vite's `?url`, never from a CDN. Under Node
 * (tests) the loader finds the binary next to itself.
 */
import type { Highs } from 'highs'

let loading: Promise<Highs> | null = null

export function loadHighs(): Promise<Highs> {
  loading ??= (async () => {
    const { default: load } = await import('highs')
    if (typeof document === 'undefined') return load()
    const { default: wasm } = await import('highs/runtime?url')
    // `?url` is relative to the page in production builds (base './'), absolute in development.
    return load({ locateFile: () => new URL(wasm, document.baseURI).href })
  })()
  loading.catch(() => {
    loading = null
  })
  return loading
}
