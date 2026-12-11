/**
 * "What would these cells be if those cells held other values?" for one
 * workbook, without touching it. The one interface all four what-if tools
 * calculate through.
 *
 * The work happens in the formula engine (see scratch.ts): in the app that is
 * the formula worker, reached over Univer's RPC channel; in tests it is the
 * engine on the test's own thread. This file adds what callers want on top:
 * batches cut into chunks so a long run reports progress and can be cancelled
 * between chunks, and plain cell references in and values out.
 */
import type { CellRef, CellValue } from './refs'
import type { ScratchEngine } from './scratch'

export interface BatchOptions {
  /** Called as evaluations complete. */
  onProgress?: (done: number, total: number) => void
  /** Checked between chunks; return true to stop. */
  isCancelled?: () => boolean
  /** Monte Carlo: case `i` is trial `i`, and RISK.* functions draw from this seed (see scratch.ts). */
  seed?: number
  /** Formula cells the targets depend on: later evaluations skip every other formula (see scratch.ts). */
  keep?: CellRef[]
}

export interface BatchResult {
  /** `values[case][target]`; shorter than the cases given when the run was cancelled. */
  values: CellValue[][]
  cancelled: boolean
}

export interface Evaluator {
  /** Values of `targets` with each cell in `overrides` set to the given value. Formula errors come back as text (`#DIV/0!`). */
  evaluate(overrides: Map<CellRef, CellValue>, targets: CellRef[]): Promise<CellValue[]>
  /**
   * Many evaluations of the same input cells. `cases[i][j]` is the value of `inputs[j]` in
   * evaluation `i` (`undefined` leaves that cell as it is).
   */
  evaluateBatch(inputs: CellRef[], cases: Array<Array<CellValue | undefined>>, targets: CellRef[], options?: BatchOptions): Promise<BatchResult>
  /** For each target, whether it is a formula that depends (directly or not) on any of the inputs. */
  dependsOn(inputs: CellRef[], targets: CellRef[]): Promise<boolean[]>
}

/** Aim for chunks this long, so progress and cancellation stay responsive without paying the RPC cost per evaluation. */
const CHUNK_MS = 60
const MAX_CHUNK = 2000

const plain = ({ sheetId, row, column }: CellRef) => ({ sheetId, row, column })

export function createEvaluator(engine: ScratchEngine, unitId: string): Evaluator {
  const evaluateBatch: Evaluator['evaluateBatch'] = async (inputs, cases, targets, options = {}) => {
    const request = { unitId, inputs: inputs.map(plain), targets: targets.map(plain), ...(options.keep ? { keep: options.keep.map(plain) } : {}) }
    const values: CellValue[][] = []
    // The first evaluation of new inputs also works out the calculation plan, which says nothing about the rest.
    let size = 1
    while (values.length < cases.length) {
      if (options.isCancelled?.()) return { values, cancelled: true }
      const chunk = cases.slice(values.length, values.length + size)
      const started = performance.now()
      const sampling = options.seed === undefined ? undefined : { seed: options.seed, firstTrial: values.length }
      const response = await engine.run({ ...request, cases: chunk, ...(sampling ? { sampling } : {}) })
      values.push(...response.values)
      options.onProgress?.(values.length, cases.length)
      if (response.cancelled) return { values, cancelled: true }
      const perCase = (performance.now() - started) / chunk.length
      size = values.length <= 1 ? 4 : Math.max(1, Math.min(MAX_CHUNK, Math.floor(CHUNK_MS / Math.max(perCase, 0.01))))
    }
    return { values, cancelled: false }
  }

  return {
    async evaluate(overrides, targets) {
      const inputs = [...overrides.keys()]
      const { values, cancelled } = await evaluateBatch(inputs, [inputs.map((cell) => overrides.get(cell)!)], targets)
      if (cancelled || !values.length) throw new Error('The calculation was stopped.')
      return values[0]
    },
    evaluateBatch,
    dependsOn: (inputs, targets) => engine.depends({ unitId, inputs: inputs.map(plain), targets: targets.map(plain) }),
  }
}
