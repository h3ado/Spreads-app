/**
 * One line of text per step, for the editor's formula bar and tooltips:
 * `Filter rows: [City] equals "Paris" and [Amount] > 10`. Pure.
 */
import {
  AGGREGATE_LABELS, FILTER_OP_LABELS, type FilterCondition, type FilterGroup, JOIN_LABELS, type Scalar, type Step, TARGET_TYPE_LABELS, TEXT_TRANSFORM_LABELS,
} from './model'

const col = (name: string) => `[${name.replace(/]/g, ']]')}]`
const cols = (names: readonly string[]) => (names.length ? names.map(col).join(', ') : 'all columns')
const value = (v: Scalar | undefined) => (v === null || v === undefined ? 'null' : typeof v === 'string' ? `"${v.replace(/"/g, '""')}"` : String(v))

function condition(c: FilterCondition): string {
  const op = FILTER_OP_LABELS[c.op]
  if (c.op === 'blank' || c.op === 'notBlank') return `${col(c.column)} ${op}`
  if (c.op === 'between') return `${col(c.column)} ${op} ${value(c.value)} and ${value(c.value2)}`
  return `${col(c.column)} ${op} ${value(c.value)}${c.caseSensitive ? ' (match case)' : ''}`
}

export function describeFilter(group: FilterGroup, nested = false): string {
  if (!group.items.length) return 'keep all rows'
  const parts = group.items.map((item) => ('items' in item ? describeFilter(item, true) : condition(item)))
  const text = parts.join(` ${group.join} `)
  return nested && parts.length > 1 ? `(${text})` : text
}

export function describeStep(step: Step, queryName: (id: string) => string = (id) => id): string {
  switch (step.type) {
    case 'filter': return `Filter rows: ${describeFilter(step.group)}`
    case 'keepColumns': return `Keep columns ${cols(step.columns)}`
    case 'removeColumns': return `Remove columns ${cols(step.columns)}`
    case 'reorderColumns': return `Move ${cols(step.columns)} to the front`
    case 'rename': return `Rename ${step.renames.map((r) => `${col(r.from)} to ${col(r.to)}`).join(', ')}`
    case 'changeType': return `Change type: ${step.changes.map((c) => `${col(c.column)} to ${TARGET_TYPE_LABELS[c.to]}`).join(', ')}${step.locale ? ` (decimal "${step.locale.decimal}", dates ${step.locale.dateOrder.toUpperCase()})` : ''}`
    case 'split': {
      const how = step.mode === 'chars'
        ? `every ${step.chars ?? 1} character${(step.chars ?? 1) === 1 ? '' : 's'}`
        : `${step.at === 'left' ? 'the left-most' : step.at === 'right' ? 'the right-most' : 'each'} ${value(step.delimiter ?? '')}`
      return `Split ${col(step.column)} at ${how}${step.intoRows ? ' into rows' : step.at === 'left' || step.at === 'right' ? ' into 2 columns' : ` into ${step.parts ?? 2} columns`}`
    }
    case 'mergeColumns': return `Merge ${cols(step.columns)} with ${value(step.separator)} as ${col(step.name)}`
    case 'unpivot': return `Unpivot ${step.mode === 'other' ? `all but ${cols(step.columns)}` : cols(step.columns)} into ${col(step.attribute)} and ${col(step.value)}`
    case 'pivot': return `Pivot ${col(step.column)} (${step.values.length} values) with ${AGGREGATE_LABELS[step.aggregate]} of ${col(step.valueColumn)}`
    case 'groupBy': return `Group by ${step.keys.length ? cols(step.keys) : 'nothing'}: ${step.aggregates.map((a) => `${col(a.name)} = ${AGGREGATE_LABELS[a.op]}${a.op === 'countRows' ? '' : ` of ${col(a.column ?? '')}`}`).join(', ')}`
    case 'removeDuplicates': return `Remove duplicates by ${cols(step.columns)}`
    case 'fill': return `Fill ${step.direction} ${cols(step.columns)}`
    case 'replace': return `Replace ${step.match === 'contains' ? 'text' : 'value'} ${value(step.find)} with ${value(step.replace)} in ${cols(step.columns)}${step.caseSensitive ? ' (match case)' : ''}`
    case 'transform': return `${TEXT_TRANSFORM_LABELS[step.op]} ${cols(step.columns)}`
    case 'addColumn': return `${col(step.name)} = ${step.expression}`
    case 'sort': return `Sort by ${step.keys.map((k) => `${col(k.column)} ${k.descending ? 'descending' : 'ascending'}`).join(', ')}`
    case 'keepRows': return `Keep ${step.mode} ${step.count} rows`
    case 'merge': return `Merge with "${queryName(step.queryId)}" (${JOIN_LABELS[step.join].split(' (')[0]}) on ${step.keys.map((k) => `${col(k.left)} = ${col(k.right)}`).join(' and ')}${step.expand.length ? `, adding ${cols(step.expand)}` : ''}`
    case 'append': return `Append ${step.queryIds.map((id) => `"${queryName(id)}"`).join(', ')}`
  }
}
