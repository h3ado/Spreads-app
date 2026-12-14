/**
 * The controller of the running spreadsheet. Chart components are created by
 * Univer, not by this code, so they cannot be handed the controller as a prop;
 * they read it from here instead.
 */
import type { ChartController } from './controller'

let current: ChartController | null = null

export function getController(): ChartController | null {
  return current
}

export function setController(controller: ChartController | null): void {
  current = controller
}

let loader: (() => Promise<ChartController | null>) | null = null

/** Set by installCharts: starts the lazy charts chunk if it is not running yet. */
export function setChartsLoader(load: (() => Promise<ChartController | null>) | null): void {
  loader = load
}

/** The controller, loading the charts chunk first if needed (null when charts are not installed). */
export function loadCharts(): Promise<ChartController | null> {
  return current ? Promise.resolve(current) : loader ? loader() : Promise.resolve(null)
}
