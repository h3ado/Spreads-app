/**
 * By-example programs and the query steps they become.
 *
 * A program is either a concatenation of parts (constant text, or one source column
 * cleaned → extracted → re-cased → padded; or a number/date/digit-pattern format of one)
 * or a lookup table on one column. `toSteps` turns a program into ordinary query steps
 * (the steps are the program: they are shown, edited and saved like any other), and
 * `simulate` runs those steps on one row in JavaScript, with the same rules as the SQL
 * (values.ts), so the preview shows what loading will give. Pure.
 */
import type { CellScalar, ColumnKind } from '../../data/model'
import { describeAffix, describeExtract } from '../describe'
import type { StepBody, TextTransform } from '../model'
import {
  affixText, type ExtractSpec, extractText, formatDateText, formatNumberText, mapText, maskText, numberOf, replaceText, transformText, valueText,
} from './values'

export type Case = 'none' | Extract<TextTransform, 'upper' | 'lower' | 'proper'>
export type Clean = 'none' | 'trim' | 'collapse'

export type PartOp =
  | { op: 'extract'; spec: ExtractSpec }
  | { op: 'replace'; find: string; replace: string }

export type TextPart = { kind: 'text'; source: number; clean: Clean; op: PartOp | null; trimAfter: boolean; case: Case; pad: number }

export type Part =
  | { kind: 'const'; text: string }
  | TextPart
  | { kind: 'number'; source: number; decimals: number; thousands: boolean }
  | { kind: 'date'; source: number; from: string | null; to: string }
  | { kind: 'mask'; source: number; pattern: string }

export type Program =
  | { kind: 'concat'; parts: Part[] }
  | { kind: 'map'; source: number; pairs: Array<{ from: string; to: string }> }

export interface SourceColumn {
  name: string
  kind: ColumnKind
}

// ------------------------------------------------------------------ running one part (the search's fast path)

/** One part on one row's source values; null where it gives nothing. Same result as its steps. */
export function evalPart(part: Part, values: readonly CellScalar[], columns: readonly SourceColumn[]): string | null {
  if (part.kind === 'const') return part.text
  const kind = columns[part.source].kind
  const value = values[part.source]
  switch (part.kind) {
    case 'number': return formatNumberText(numberOf(value, kind), part.decimals, part.thousands)
    case 'date': return formatDateText(value, kind, part.from ?? undefined, part.to)
    case 'mask': return maskText(valueText(value, kind), part.pattern)
    case 'text': return textPart(part, valueText(value, kind))
  }
}

export function textPart(part: TextPart, text: string | null): string | null {
  let t = text
  if (part.clean !== 'none') t = transformText(t, part.clean)
  if (part.op?.op === 'extract') t = extractText(t, part.op.spec)
  else if (part.op?.op === 'replace') t = replaceText(t, part.op.find, part.op.replace)
  if (part.trimAfter) t = transformText(t, 'trim')
  if (part.case !== 'none') t = transformText(t, part.case)
  if (part.pad) t = affixText(t, '', '', part.pad, '0')
  return t
}

// ------------------------------------------------------------------ steps

export interface StepsContext {
  columns: readonly SourceColumn[]
  /** replace: the program's only source column is rewritten; add: a new column `target` is added. */
  mode: 'replace' | 'add'
  /** The column written: the source column (replace) or the new column's name (add). */
  target: string
}

interface Slot {
  /** Column holding this part while the steps run. */
  column: string
  part: Exclude<Part, { kind: 'const' }>
  prefix: string
  suffix: string
}

const exprColumn = (name: string) => `[${name.replace(/]/g, ']]')}]`

/** A column name not used yet (names compare without case). */
function freeName(wanted: string, taken: Set<string>): string {
  let name = wanted
  for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${wanted} (${n})`
  taken.add(name.toLowerCase())
  return name
}

const needsText = (part: Exclude<Part, { kind: 'const' }>) => part.kind === 'text' && (part.clean !== 'none' || part.op?.op === 'replace' || part.trimAfter || part.case !== 'none')

/** The steps of a part acting on `column` (already holding the source value), plus its constants. */
function partSteps(slot: Slot, kind: ColumnKind, skipCase: boolean, skipClean: boolean): StepBody[] {
  const { part, column } = slot
  const steps: StepBody[] = []
  const transform = (op: TextTransform) => steps.push({ type: 'transform', columns: [column], op })
  let pad = 0
  if (part.kind === 'text') {
    if (kind !== 'text' && needsText(part)) steps.push({ type: 'changeType', changes: [{ column, to: 'text' }] })
    if (part.clean !== 'none' && !skipClean) transform(part.clean)
    if (part.op?.op === 'extract') steps.push({ type: 'extract', column, ...part.op.spec })
    else if (part.op?.op === 'replace') steps.push({ type: 'replace', columns: [column], find: part.op.find, replace: part.op.replace, match: 'contains', caseSensitive: true })
    if (part.trimAfter) transform('trim')
    if (part.case !== 'none' && !skipCase) transform(part.case)
    pad = part.pad
  } else if (part.kind === 'number') steps.push({ type: 'formatNumber', column, decimals: part.decimals, thousands: part.thousands })
  else if (part.kind === 'date') steps.push({ type: 'formatDate', column, ...(part.from && kind !== 'date' && kind !== 'datetime' ? { from: part.from } : {}), to: part.to })
  else steps.push({ type: 'mask', column, pattern: part.pattern })
  if (pad || slot.prefix || slot.suffix) {
    const affix: StepBody = { type: 'affix', column }
    if (slot.prefix) affix.prefix = slot.prefix
    if (slot.suffix) affix.suffix = slot.suffix
    if (pad) affix.padLength = pad
    steps.push(affix)
  }
  return steps
}

/** Dynamic parts with the constants around them: the uniform separator, or prefixes/suffixes. */
function layout(parts: readonly Part[]): { slots: Array<Omit<Slot, 'column'>>; separator: string } {
  const dynamic = parts.flatMap((p, i) => (p.kind === 'const' ? [] : [i]))
  const constsBetween = (from: number, to: number) => parts.slice(from, to).map((p) => (p.kind === 'const' ? p.text : '')).join('')
  const lead = constsBetween(0, dynamic[0])
  const trail = constsBetween(dynamic[dynamic.length - 1] + 1, parts.length)
  const gaps = dynamic.slice(1).map((at, k) => constsBetween(dynamic[k] + 1, at))
  const uniform = dynamic.length > 1 && !lead && !trail && gaps.every((g) => g === gaps[0])
  const slots = dynamic.map((at, k) => ({
    part: parts[at] as Exclude<Part, { kind: 'const' }>,
    prefix: k === 0 ? lead : '',
    suffix: uniform ? '' : k === dynamic.length - 1 ? trail : gaps[k],
  }))
  return { slots, separator: uniform ? gaps[0] : '' }
}

/** The case transform every text part shares and the constants survive (a candidate for applying once after merging), or null. */
function sharedCase(slots: ReadonlyArray<Omit<Slot, 'column'>>, separator: string): Exclude<Case, 'none'> | null {
  const cases = new Set(slots.map((s) => (s.part.kind === 'text' ? s.part.case : 'x')))
  if (cases.size !== 1) return null
  const c = [...cases][0] as Case | 'x'
  if (c === 'none' || c === 'x') return null as null
  const consts = [separator, ...slots.flatMap((s) => [s.prefix, s.suffix])].join('')
  return transformText(consts, c) === consts ? c : null
}

/**
 * The query steps that compute a program into `ctx.target`. Replace mode keeps the
 * column where it is; add mode appends the new column. Temporary columns for the
 * parts of a concatenation are merged away by the last steps.
 */
export function toSteps(program: Program, ctx: StepsContext, options: { hoistCase?: boolean } = {}): StepBody[] {
  const taken = new Set(ctx.columns.map((c) => c.name.toLowerCase()))
  const kindOf = (source: number) => ctx.columns[source].kind
  const nameOf = (source: number) => ctx.columns[source].name
  const copy = (source: number, name: string, asText: boolean): StepBody => ({ type: 'addColumn', name, expression: asText ? `TEXT(${exprColumn(nameOf(source))})` : exprColumn(nameOf(source)) })
  if (ctx.mode === 'add') taken.add(ctx.target.toLowerCase())

  if (program.kind === 'map') {
    const steps: StepBody[] = []
    let column = nameOf(program.source)
    if (ctx.mode === 'add') {
      steps.push(copy(program.source, ctx.target, false))
      column = ctx.target
    }
    steps.push({ type: 'mapValues', column, pairs: program.pairs.map((p) => ({ ...p })), otherwise: 'keep' })
    return steps
  }

  const { slots, separator } = layout(program.parts)
  if (!slots.length) return []
  const sourceOf = (slot: Omit<Slot, 'column'>) => slot.part.source

  // One part: its steps on the column itself (replace) or on a copy (add).
  if (slots.length === 1) {
    const slot = slots[0]
    const steps: StepBody[] = []
    let column = nameOf(sourceOf(slot))
    let kind = kindOf(sourceOf(slot))
    if (ctx.mode === 'add') {
      const asText = kind !== 'text' && needsText(slot.part)
      steps.push(copy(sourceOf(slot), ctx.target, asText))
      column = ctx.target
      if (asText) kind = 'text'
    }
    return [...steps, ...partSteps({ ...slot, column }, kind, false, false)]
  }

  const shared = options.hoistCase === false ? null : sharedCase(slots, separator)
  const plain = (s: Omit<Slot, 'column'>) => s.part.kind === 'text' && s.part.clean === 'none' && !s.part.op && !s.part.trimAfter && (s.part.case === 'none' || shared !== null) && !s.part.pad && !s.prefix && !s.suffix
  const sources = new Set(slots.map(sourceOf))

  // Whole columns joined by one separator, as a new column: one Merge Columns step keeping them.
  if (ctx.mode === 'add' && slots.every(plain) && sources.size === slots.length) {
    const steps: StepBody[] = [{ type: 'mergeColumns', columns: slots.map((s) => nameOf(sourceOf(s))), separator, name: ctx.target, keep: true }]
    if (shared) steps.push({ type: 'transform', columns: [ctx.target], op: shared })
    return steps
  }

  // Parts that are pieces of one column split by one delimiter: Split Column, then Merge Columns.
  const split = splitRoute(slots)
  if (split && sources.size === 1) {
    const steps: StepBody[] = []
    const source = sourceOf(slots[0])
    let column = nameOf(source)
    let kind = kindOf(source)
    const first = slots[0].part as TextPart
    if (ctx.mode === 'add') {
      steps.push(copy(source, ctx.target, kind !== 'text'))
      column = ctx.target
      kind = 'text'
    } else if (kind !== 'text') {
      steps.push({ type: 'changeType', changes: [{ column, to: 'text' }] })
      kind = 'text'
    }
    if (first.clean !== 'none') steps.push({ type: 'transform', columns: [column], op: first.clean })
    const parts = split.max
    const partNames = Array.from({ length: parts }, (_, i) => `${column}.${i + 1}`)
    if (partNames.some((n) => taken.has(n.toLowerCase()) && n.toLowerCase() !== column.toLowerCase())) return generalSteps()
    steps.push({ type: 'split', column, mode: 'delimiter', delimiter: split.delimiter, at: 'each', parts })
    const used = slots.map((s) => partNames[((s.part as TextPart).op as { spec: ExtractSpec }).spec.index! - 1])
    slots.forEach((s, k) => {
      const part = s.part as TextPart
      if (part.case !== 'none' && !shared) steps.push({ type: 'transform', columns: [used[k]], op: part.case })
    })
    steps.push({ type: 'mergeColumns', columns: used, separator, name: column })
    const unused = partNames.filter((n) => !used.includes(n))
    if (unused.length) steps.push({ type: 'removeColumns', columns: unused })
    if (shared) steps.push({ type: 'transform', columns: [column], op: shared })
    return steps
  }
  return generalSteps()

  function generalSteps(): StepBody[] {
    const steps: StepBody[] = []
    const allText = slots.every((s) => s.part.kind === 'text')
    // Replace mode: the first part is the column itself; the others start as copies of it, made before it changes.
    const sharedClean = ctx.mode === 'replace' && allText && new Set(slots.map((s) => (s.part as TextPart).clean)).size === 1 ? (slots[0].part as TextPart).clean : 'none'
    const names: string[] = []
    const kinds: ColumnKind[] = []
    const base = ctx.mode === 'replace' ? nameOf(sourceOf(slots[0])) : ctx.target
    if (ctx.mode === 'replace' && sharedClean !== 'none') {
      const kind = kindOf(sourceOf(slots[0]))
      if (kind !== 'text') steps.push({ type: 'changeType', changes: [{ column: base, to: 'text' }] })
      steps.push({ type: 'transform', columns: [base], op: sharedClean })
    }
    slots.forEach((slot, k) => {
      const source = sourceOf(slot)
      let kind = kindOf(source)
      if (sharedClean !== 'none') kind = 'text'
      if (ctx.mode === 'replace' && k === 0) {
        names.push(base)
        kinds.push(kind)
        return
      }
      const name = k === 0 ? ctx.target : freeName(`${base} (${k + 1})`, taken)
      const asText = kind !== 'text' && needsText(slot.part)
      steps.push(copy(source, name, asText))
      names.push(name)
      kinds.push(asText ? 'text' : kind)
    })
    slots.forEach((slot, k) => steps.push(...partSteps({ ...slot, column: names[k] }, kinds[k], shared !== null, sharedClean !== 'none')))
    steps.push({ type: 'mergeColumns', columns: names, separator, name: base })
    if (shared) steps.push({ type: 'transform', columns: [base], op: shared })
    return steps
  }
}

/** Whether every part is "part N split by D" of one column (each N once), with nothing else per part but a case. */
function splitRoute(slots: ReadonlyArray<Omit<Slot, 'column'>>): { delimiter: string; max: number } | null {
  let delimiter: string | null = null
  let clean: Clean | null = null
  const indexes = new Set<number>()
  for (const slot of slots) {
    const part = slot.part
    if (part.kind !== 'text' || part.op?.op !== 'extract' || part.op.spec.mode !== 'token' || part.trimAfter || part.pad || slot.prefix || slot.suffix) return null
    const { index, delimiter: d } = part.op.spec
    if (!d || !index || index < 1 || index > 20 || indexes.has(index)) return null
    if (delimiter !== null && d !== delimiter) return null
    if (clean !== null && part.clean !== clean) return null
    if (part.source !== slots[0].part.source) return null
    delimiter = d
    clean = part.clean
    indexes.add(index)
  }
  return delimiter ? { delimiter, max: Math.max(...indexes) } : null
}

// ------------------------------------------------------------------ simulating the steps on one row

interface Cell {
  v: CellScalar
  kind: ColumnKind
}

/**
 * Runs the steps `toSteps` makes on one row: `values` are the row's values of `columns`.
 * Returns the value of `target` afterwards (text, or null for a blank). Only the step
 * types `toSteps` writes are understood.
 */
export function simulate(steps: readonly StepBody[], columns: readonly SourceColumn[], values: readonly CellScalar[], target: string): string | null {
  const row = new Map<string, Cell>()
  columns.forEach((c, i) => row.set(c.name.toLowerCase(), { v: values[i] ?? null, kind: c.kind }))
  const get = (name: string): Cell => row.get(name.toLowerCase()) ?? { v: null, kind: 'text' }
  const text = (name: string) => {
    const cell = get(name)
    return valueText(cell.v, cell.kind)
  }
  const put = (name: string, v: string | null) => row.set(name.toLowerCase(), { v, kind: 'text' })
  for (const step of steps) {
    switch (step.type) {
      case 'addColumn': {
        const m = /^(TEXT\()?\[((?:[^\]]|\]\])*)\]\)?$/.exec(step.expression)
        if (!m) throw new Error(`Cannot simulate the expression ${step.expression}`)
        const from = get(m[2].replace(/]]/g, ']'))
        row.set(step.name.toLowerCase(), m[1] ? { v: valueText(from.v, from.kind), kind: 'text' } : { ...from })
        break
      }
      case 'changeType': for (const c of step.changes) put(c.column, text(c.column)); break
      case 'transform': for (const c of step.columns) put(c, transformText(text(c), step.op)); break
      case 'replace': for (const c of step.columns) put(c, replaceText(text(c), String(step.find ?? ''), String(step.replace ?? ''))); break
      case 'extract': put(step.column, extractText(text(step.column), step)); break
      case 'affix': put(step.column, affixText(text(step.column), step.prefix, step.suffix, step.padLength ?? 0, step.padChar || '0')); break
      case 'formatNumber': {
        const cell = get(step.column)
        put(step.column, formatNumberText(numberOf(cell.v, cell.kind), step.decimals, step.thousands))
        break
      }
      case 'formatDate': {
        const cell = get(step.column)
        put(step.column, formatDateText(cell.v, cell.kind, step.from, step.to))
        break
      }
      case 'mask': put(step.column, maskText(text(step.column), step.pattern)); break
      case 'mapValues': put(step.column, mapText(text(step.column), step.pairs, step.otherwise)); break
      case 'split': {
        const value = text(step.column)
        const parts = value === null ? [] : value.split(step.delimiter ?? '')
        for (let i = 0; i < (step.parts ?? 2); i++) put(`${step.column}.${i + 1}`, parts[i] === undefined || parts[i] === '' ? null : parts[i])
        row.delete(step.column.toLowerCase())
        break
      }
      case 'mergeColumns': {
        const joined = step.columns.map((c) => text(c)).filter((v): v is string => v !== null).join(step.separator)
        if (!step.keep) for (const c of step.columns) row.delete(c.toLowerCase())
        put(step.name, joined)
        break
      }
      case 'removeColumns': for (const c of step.columns) row.delete(c.toLowerCase()); break
      default: throw new Error(`Cannot simulate a ${step.type} step`)
    }
  }
  return text(target)
}

// ------------------------------------------------------------------ words

const CASE_WORDS: Record<Case, string> = { none: '', upper: 'Upper case', lower: 'Lower case', proper: 'Capitalize Each Word' }
const q = (text: string) => `'${text}'`

/** A part in plain words: "Text after '-' → Upper case → Trim". */
export function describePart(part: Part, columns: readonly SourceColumn[]): string {
  if (part.kind === 'const') return q(part.text)
  const name = columns[part.source]?.name ?? '?'
  switch (part.kind) {
    case 'number': return `${name} → ${part.decimals} decimal${part.decimals === 1 ? '' : 's'}${part.thousands ? ' with thousands separators' : ''}`
    case 'date': return `${name} → date${part.from ? ` read as ${part.from}` : ''} written as ${part.to}`
    case 'mask': return `${name} → digits as ${q(part.pattern)}`
    case 'text': {
      const words = [name]
      if (part.clean === 'trim') words.push('Trim')
      if (part.clean === 'collapse') words.push('Trim and collapse spaces')
      if (part.op?.op === 'extract') words.push(describeExtract({ type: 'extract', column: name, ...part.op.spec }))
      if (part.op?.op === 'replace') words.push(`Replace ${q(part.op.find)} with ${q(part.op.replace)}`)
      if (part.trimAfter) words.push('Trim')
      if (part.case !== 'none') words.push(CASE_WORDS[part.case])
      if (part.pad) words.push(describeAffix({ type: 'affix', column: name, padLength: part.pad }))
      return words.join(' → ')
    }
  }
}

export function describeProgram(program: Program, columns: readonly SourceColumn[]): string {
  if (program.kind === 'map') return `${columns[program.source]?.name ?? '?'} → ${program.pairs.map((p) => `${q(p.from)} as ${q(p.to)}`).join(', ')}`
  return program.parts.map((p) => describePart(p, columns)).join(' + ')
}
