/**
 * Formula results as a notebook shows them. Pure.
 */
import { formatValue } from '../charts/format'
import { generalNumber } from '../print/cells'

export type Scalar = string | number | boolean | null | { error: string }

export interface ShownValue {
  text: string
  kind: 'number' | 'text' | 'boolean' | 'error' | 'empty'
}

export const ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA', '#CYCLE!', '#CONNECT!', '#BLOCKED!', '#FIELD!', '#UNKNOWN!', '#BUSY!'])

/** The engine's answer as one value (top-left of an array). */
export function scalarOf(value: unknown): Scalar {
  let v = value
  while (Array.isArray(v)) v = v[0]
  if (v && typeof v === 'object' && 'v' in (v as Record<string, unknown>)) v = (v as { v: unknown }).v
  if (v === undefined || v === null || v === '') return null
  if (typeof v === 'number' || typeof v === 'boolean') return v
  const text = String(v)
  return ERRORS.has(text) ? { error: text } : text
}

/** A value with an Excel number format (General when empty). */
export function showValue(value: Scalar, format = ''): ShownValue {
  if (value === null) return { text: '', kind: 'empty' }
  if (typeof value === 'object') return { text: value.error, kind: 'error' }
  if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE', kind: 'boolean' }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return { text: '#NUM!', kind: 'error' }
    const text = format.trim() && !/^general$/i.test(format.trim()) ? safeFormat(value, format) : generalNumber(value)
    return { text, kind: 'number' }
  }
  return { text: value, kind: 'text' }
}

function safeFormat(value: number, format: string): string {
  try {
    return formatValue(value, format) || generalNumber(value)
  } catch {
    return generalNumber(value)
  }
}

/** Common formats offered for a formula block. */
export const FORMAT_PRESETS: Array<{ label: string; format: string }> = [
  { label: 'Automatic', format: '' },
  { label: 'Number 1,234.5', format: '#,##0.0' },
  { label: 'Whole number 1,235', format: '#,##0' },
  { label: 'Currency $1,234.50', format: '$#,##0.00' },
  { label: 'Percent 12.3%', format: '0.0%' },
  { label: 'Date', format: 'yyyy-mm-dd' },
]
