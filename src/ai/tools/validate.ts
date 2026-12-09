/**
 * Checks a tool input against its schema before anything runs. With eager input
 * streaming the API no longer validates tool inputs, and the SDK's tolerant JSON
 * parser can hand back a silently truncated object, so this is the only guard
 * between a cut-off or malformed input and the workbook (shared/tool-use-concepts.md,
 * "Eager input streaming"). Covers the subset of JSON Schema the tool schemas use.
 */
import type { Schema } from './schemas'

function typeOf(value: unknown): string {
  if (value === null) return 'null'
  if (Array.isArray(value)) return 'array'
  if (typeof value === 'number') return Number.isInteger(value) ? 'integer' : 'number'
  return typeof value
}

function matchesType(value: unknown, type: string): boolean {
  const actual = typeOf(value)
  return actual === type || (type === 'number' && actual === 'integer')
}

/** @returns the problems found, empty when the input is valid */
export function validateInput(value: unknown, schema: Schema, path = 'input'): string[] {
  const errors: string[] = []
  if (schema.type !== undefined) {
    const types = Array.isArray(schema.type) ? schema.type : [schema.type]
    if (!types.some((type) => matchesType(value, type))) return [`${path} must be ${types.join(' or ')}`]
  }
  if (schema.enum && !schema.enum.includes(value as never)) errors.push(`${path} must be one of ${schema.enum.join(', ')}`)
  if (typeOf(value) === 'object' && schema.properties) {
    const record = value as Record<string, unknown>
    for (const key of schema.required ?? []) if (!(key in record)) errors.push(`${path}.${key} is required`)
    for (const [key, item] of Object.entries(record)) {
      const child = schema.properties[key]
      if (!child) {
        if (schema.additionalProperties === false) errors.push(`${path}.${key} is not allowed`)
        continue
      }
      errors.push(...validateInput(item, child, `${path}.${key}`))
    }
  }
  if (Array.isArray(value) && schema.items) value.forEach((item, i) => errors.push(...validateInput(item, schema.items!, `${path}[${i}]`)))
  return errors
}
