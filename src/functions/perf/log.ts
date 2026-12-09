const warned = new Set<string>()

/** Logs once per patch that could not be installed; the engine keeps its own behaviour for that part. */
export function warnOnce(name: string, reason: string): void {
  if (warned.has(name)) return
  warned.add(name)
  console.warn(`[recalc perf] ${name} not installed: ${reason}; using the engine's own behaviour.`)
}
