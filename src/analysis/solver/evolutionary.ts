/**
 * Evolutionary: differential evolution for models that are not smooth (IF,
 * LOOKUP, ABS...) or have AllDifferent constraints.
 *
 * Constraints are handled by feasibility rules rather than a penalty weight:
 * a feasible point beats an infeasible one, two infeasible points compare by
 * their violation, two feasible ones by the objective. Integer variables are
 * rounded; an AllDifferent group is encoded as random keys whose ranking
 * gives the permutation of 1..k. Each generation is evaluated in one batch.
 */
import { createRandom } from '../stats/random'
import type { SolverOptions } from './model'
import { type Control, type Evaluation, type Problem, type SolveResult, SolverStatus, violation } from './problem'

interface Member {
  genes: number[]
  x: number[]
  value: Evaluation | null
  violation: number
  score: number
}

export async function solveEvolutionary(problem: Problem, options: SolverOptions, control: Control): Promise<SolveResult> {
  const n = problem.n
  const now = control.now ?? (() => performance.now())
  const started = now()
  const inGroup = new Map<number, number>()
  problem.groups.forEach((group, g) => group.forEach((j) => inGroup.set(j, g)))
  const lower = problem.lower.map((v, j) => (inGroup.has(j) ? 0 : v))
  const upper = problem.upper.map((v, j) => (inGroup.has(j) ? 1 : v))
  if (options.requireBounds && (lower.some((v) => !Number.isFinite(v)) || upper.some((v) => !Number.isFinite(v)))) {
    return { status: SolverStatus.BoundsRequired, x: problem.start.slice(), objective: null, iterations: 0, subproblems: 0, feasible: false }
  }
  const random = createRandom(options.seed || undefined)
  const span = (j: number) => {
    const lo = Number.isFinite(lower[j]) ? lower[j] : problem.start[j] - 10 * Math.max(1, Math.abs(problem.start[j]))
    const hi = Number.isFinite(upper[j]) ? upper[j] : problem.start[j] + 10 * Math.max(1, Math.abs(problem.start[j]))
    return [lo, hi] as const
  }
  const clamp = (v: number, j: number) => {
    const [lo, hi] = span(j)
    return Math.min(hi, Math.max(lo, v))
  }
  /** Genes to variable values: integers rounded, AllDifferent keys ranked. */
  const decode = (genes: number[]): number[] => {
    const x = genes.map((v, j) => (problem.integer[j] && !inGroup.has(j) ? Math.round(v) : v))
    for (const group of problem.groups) {
      const order = [...group].sort((a, b) => genes[a] - genes[b] || a - b)
      order.forEach((j, rank) => { x[j] = rank + 1 })
    }
    return x
  }
  const sense = problem.sense
  const objectiveScore = (value: Evaluation) => (sense === 'max' ? -value.objective : sense === 'min' ? value.objective : Math.abs(value.objective - problem.target))
  const assess = (genes: number[], value: Evaluation | null): Member => {
    const x = decode(genes)
    if (!value) return { genes, x, value, violation: Infinity, score: Infinity }
    let v = violation(problem, x, value.rows)
    if (sense === 'value') v = Math.max(v, Math.abs(value.objective - problem.target) / Math.max(1, Math.abs(problem.target)) - options.precision)
    return { genes, x, value, violation: v <= options.precision ? 0 : v, score: objectiveScore(value) }
  }
  /** Deb's rules: is a better than b? */
  const beats = (a: Member, b: Member) => (a.violation !== b.violation ? a.violation < b.violation : a.score < b.score)

  const size = Math.max(10, Math.min(options.population, 500))
  const initial: number[][] = [problem.start.map((v, j) => (inGroup.has(j) ? random() : clamp(v, j)))]
  while (initial.length < size) initial.push(problem.start.map((_, j) => {
    const [lo, hi] = span(j)
    return lo + (hi - lo) * random()
  }))
  const evaluate = async (all: number[][]) => problem.evaluate(all.map(decode))
  let population = (await evaluate(initial)).map((value, i) => assess(initial[i], value))
  if (population.every((member) => member.value === null)) {
    return { status: SolverStatus.ErrorValue, x: problem.start.slice(), objective: null, iterations: 0, subproblems: 0, feasible: false }
  }
  let best = population.reduce((a, b) => (beats(b, a) ? b : a))
  let lastImprovement = now()
  let stale = 0
  let generation = 0
  const done = (status: SolverStatus): SolveResult => ({
    status: best.violation > 0 && status !== SolverStatus.Stopped && status !== SolverStatus.TimeLimit && status !== SolverStatus.IterationLimit ? SolverStatus.Infeasible : status,
    x: best.x,
    objective: best.value?.objective ?? null,
    iterations: generation,
    subproblems: generation,
    feasible: best.violation === 0,
  })
  for (;;) {
    if (control.stopped()) return done(SolverStatus.Stopped)
    if (options.maxTime && now() - started > options.maxTime * 1000) return done(SolverStatus.TimeLimit)
    if (options.iterations && generation >= options.iterations) return done(SolverStatus.IterationLimit)
    if (now() - lastImprovement > options.maxTimeWithoutImprovement * 1000 || stale >= 100) return done(SolverStatus.NoImprovement)
    generation++
    // DE/rand-to-best/1/bin with a dithered scale factor, plus Excel-style random mutation.
    const trials = population.map((member, i) => {
      const pick = () => {
        let k: number
        do k = Math.floor(random() * population.length)
        while (k === i)
        return population[k].genes
      }
      const [a, b, c] = [pick(), pick(), pick()]
      const scale = 0.5 + 0.4 * random()
      const forced = Math.floor(random() * n)
      return member.genes.map((gene, j) => {
        let next = gene
        if (j === forced || random() < 0.9) next = a[j] + scale * (b[j] - c[j]) + 0.2 * (best.genes[j] - a[j])
        if (random() < options.mutationRate) {
          const [lo, hi] = span(j)
          next = lo + (hi - lo) * random()
        }
        return clamp(next, j)
      })
    })
    const values = await evaluate(trials)
    const previous = best
    population = population.map((member, i) => {
      const trial = assess(trials[i], values[i])
      return beats(trial, member) || (!beats(member, trial) && random() < 0.5) ? trial : member
    })
    best = population.reduce((a, b) => (beats(b, a) ? b : a))
    const gain = previous.violation !== best.violation ? Infinity : previous.score - best.score
    if (gain > options.convergence * 1e-2 * Math.max(1, Math.abs(best.score))) {
      lastImprovement = now()
      stale = 0
    } else stale++
    control.progress?.({ iteration: generation, objective: best.value?.objective ?? null, subproblems: generation, feasible: best.violation === 0 })
    // Converged: nearly the whole feasible population agrees on the objective.
    const feasible = population.filter((member) => member.violation === 0)
    if (feasible.length >= 0.99 * population.length && generation > 20) {
      const scores = feasible.map((member) => member.score)
      const spread = Math.max(...scores) - Math.min(...scores)
      if (spread <= options.convergence * Math.max(1, Math.abs(best.score))) return done(SolverStatus.ConvergedInProbability)
    }
  }
}
