import type { BaseValueObject } from '@univerjs/engine-formula'
import { NumberValueObject, StringValueObject, ValueObjectFactory } from '@univerjs/engine-formula'
import type { DateSystem } from '@univerjs/presets'
import { isRealNum } from '@univerjs/presets'

/**
 * How Univer reads a criterion written as text ("North", ">5", "=", "<>x", "a*"), copied from
 * the engine's `findCompareToken` / `createCriteriaValueObject` (object-compare.ts, 1.6.3).
 * Used only to decide whether a criterion is a plain equality that an index can answer and
 * which keys to look up; every candidate an index returns is still confirmed by the stock
 * criteria test (stock-match.ts), so a difference here can only cost speed, never a result,
 * as long as the keys cover every value the stock test would accept (see criteria.ts).
 */

const OPERATORS = ['=', '<>', '>=', '>', '<=', '<'] as const
export type Operator = (typeof OPERATORS)[number]

const NUMBER_TEXT = /^ *[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)? *$/i

export function splitOperator(text: string): [Operator, string] {
  for (const token of OPERATORS) if (text.startsWith(token)) return [token, text.substring(token.length)]
  return ['=', text]
}

export function criteriaValue(content: string, dateSystem: DateSystem): BaseValueObject {
  if (isRealNum(content)) {
    const number = Number(content)
    if (!NUMBER_TEXT.test(content) || !Number.isFinite(number)) return StringValueObject.create(content)
    return NumberValueObject.create(Math.abs(number) < 2 ** -1022 ? 0 : number)
  }
  return ValueObjectFactory.create(content, false, dateSystem)
}

/** The number a text cell stands for when compared with a numeric criterion, or null. */
export function numberFromText(text: string, dateSystem: DateSystem): number | null {
  const value = criteriaValue(text, dateSystem)
  if (!value.isNumber()) return null
  const n = Number(value.getValue())
  return Number.isFinite(n) ? n : null
}

export const isWildcard = (text: string): boolean => text.includes('*') || text.includes('?')
