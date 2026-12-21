import type { Page } from '@playwright/test'

/**
 * Frame timing inside the page for the motion measurements (tests/e2e/perf/motion.spec.ts).
 *
 * `start()` installs a requestAnimationFrame loop that records the time between frames and a
 * PerformanceObserver for long tasks (> 50 ms); `stop()` returns the summary. A "dropped" frame is a
 * whole display frame missed between two rAF callbacks (at 60 Hz a 33 ms gap counts as 1 dropped frame).
 */
export interface FrameStats {
  frames: number
  p50: number
  p95: number
  max: number
  dropped: number
  longTasks: number
  longTaskMs: number
}

export async function startFrames(page: Page): Promise<void> {
  await page.evaluate(() => {
    const w = window as unknown as { __frames?: { deltas: number[]; long: number[]; stop: () => void } }
    w.__frames?.stop()
    const deltas: number[] = []
    const long: number[] = []
    let last = performance.now()
    let running = true
    const loop = (t: number) => {
      if (!running) return
      deltas.push(t - last)
      last = t
      requestAnimationFrame(loop)
    }
    requestAnimationFrame((t) => {
      last = t
      requestAnimationFrame(loop)
    })
    const observer = new PerformanceObserver((list) => {
      for (const entry of list.getEntries()) long.push(entry.duration)
    })
    try {
      observer.observe({ type: 'longtask', buffered: false })
    } catch {
      // Long tasks are not reported in this browser.
    }
    w.__frames = {
      deltas,
      long,
      stop: () => {
        running = false
        observer.disconnect()
      },
    }
  })
}

export async function stopFrames(page: Page): Promise<FrameStats> {
  const raw = await page.evaluate(() => {
    const w = window as unknown as { __frames: { deltas: number[]; long: number[]; stop: () => void } }
    w.__frames.stop()
    return { deltas: w.__frames.deltas, long: w.__frames.long }
  })
  return summarise(raw.deltas, raw.long)
}

export function summarise(deltas: number[], long: number[]): FrameStats {
  const sorted = [...deltas].sort((a, b) => a - b)
  const pct = (p: number) => (sorted.length ? sorted[Math.min(sorted.length - 1, Math.floor(p * sorted.length))] : NaN)
  // The display's own frame interval (60 or 120 Hz), from the typical gap.
  const frame = pct(0.5) > 12 ? 1000 / 60 : 1000 / 120
  return {
    frames: deltas.length,
    p50: pct(0.5),
    p95: pct(0.95),
    max: sorted.at(-1) ?? NaN,
    dropped: deltas.reduce((n, d) => n + Math.max(0, Math.round(d / frame) - 1), 0),
    longTasks: long.length,
    longTaskMs: long.reduce((a, b) => a + b, 0),
  }
}

export const describeFrames = (s: FrameStats) =>
  `${s.frames} frames, p50 ${s.p50.toFixed(1)} ms, p95 ${s.p95.toFixed(1)} ms, max ${s.max.toFixed(0)} ms, dropped ${s.dropped}, long tasks ${s.longTasks} (${s.longTaskMs.toFixed(0)} ms)`
