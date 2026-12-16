import type { ArrayValueObject, BaseFunction, BaseValueObject } from '@univerjs/engine-formula'
import type { Position } from './lookup-index'
import { ErrorType, ErrorValueObject, NumberValueObject, stripErrorMargin } from '@univerjs/engine-formula'
import { builtin } from '../builtin'
import { Xmatch as CorrectedXmatch } from '../xmatch'
import { isWildcard } from './criteria-text'
import { findExact } from './lookup-index'

/**
 * XLOOKUP, XMATCH, MATCH, VLOOKUP, HLOOKUP (and so INDEX/MATCH): exact-match lookups through
 * a per-calculation index of the lookup array (lookup-index.ts) instead of a linear scan per
 * formula. Each class overrides only the stock method that searches, so all argument handling,
 * array lookup values, result shaping and errors stay Univer's.
 *
 * Only exact match, first-to-last or last-to-first, goes through the index. Approximate,
 * wildcard and binary-search modes, and lookup values that can equal a blank cell (blank, 0,
 * "", FALSE for the functions that compare with `=`), or dates (compared with extra rounding),
 * go to the stock search.
 */

/** A stock class with its internal methods reachable (they are not in Univer's type declarations). */
type Internals = BaseFunction & Record<string, (...args: never[]) => unknown>
type InternalsClass = new (...args: ConstructorParameters<typeof BaseFunction>) => Internals

const stockClass = (name: string) => builtin(name) as unknown as InternalsClass

function stock<T>(cls: InternalsClass, method: string, self: unknown, args: unknown[]): T {
  return (cls.prototype[method] as (...a: unknown[]) => T).apply(self, args)
}

const isDate = (value: BaseValueObject) => value.isNumber() && value.isDateFormat()
const isWildcardText = (value: BaseValueObject) => value.isString() && isWildcard(String(value.getValue()))

/**
 * Whether `value` is one the `=`-based searches (XMATCH, VLOOKUP, HLOOKUP) can take through the
 * index: a blank cell compares equal to 0, "" and FALSE there, and blanks are not indexed.
 */
function equalsSearchable(value: BaseValueObject): boolean {
  if (value.isNumber()) return !value.isDateFormat() && stripErrorMargin(Number(value.getValue())) !== 0
  if (value.isString()) return value.getValue() !== '' && !isWildcardText(value)
  if (value.isBoolean()) return value.getValue() === true
  return false
}

/** The stock `=` test of the array searches (ArrayValueObject.isEqual, cell by cell). */
function equalTo(value: BaseValueObject) {
  return (cell: BaseValueObject) => {
    if (cell.isError()) return false
    const result = cell.compare(value, '=' as never) as BaseValueObject
    return result.isBoolean() && result.getValue() === true
  }
}

const ordinal = (array: ArrayValueObject, position: Position) =>
  NumberValueObject.create((array.getRowCount() === 1 ? position.column : position.row) + 1)

const XlookupBase = stockClass('XLOOKUP')
export class Xlookup extends XlookupBase {
  _findPosition(value: BaseValueObject, searchArray: BaseValueObject, matchMode: number, searchMode: number) {
    if (matchMode === 0 && (searchMode === 1 || searchMode === -1) && !value.isNull() && !isDate(value)) {
      const found = findExact(searchArray, value, (cell) => stock<boolean>(XlookupBase, '_isExactMatch', this, [cell, value]), searchMode === -1)
      if (found !== undefined) return found ?? undefined
    }
    return stock(XlookupBase, '_findPosition', this, [value, searchArray, matchMode, searchMode])
  }
}

// Extends the corrected XMATCH (search mode -2, src/functions/xmatch.ts), not Univer's directly.
const XmatchBase = CorrectedXmatch as unknown as InternalsClass
export class Xmatch extends XmatchBase {
  _getResult(lookupValue: BaseValueObject, lookupArray: BaseValueObject, matchMode: number, searchMode: number) {
    if (matchMode === 0 && (searchMode === 1 || searchMode === -1) && equalsSearchable(lookupValue)) {
      const found = findExact(lookupArray, lookupValue, equalTo(lookupValue), searchMode === -1)
      if (found !== undefined) return found ? ordinal(lookupArray as ArrayValueObject, found) : ErrorValueObject.create(ErrorType.NA)
    }
    return stock(XmatchBase, '_getResult', this, [lookupValue, lookupArray, matchMode, searchMode])
  }
}

const MatchBase = stockClass('MATCH')
export class Match extends MatchBase {
  _handleSingleObject(value: BaseValueObject, searchArray: BaseValueObject, matchType: number) {
    if (matchType === 0) {
      // As the stock search: a blank lookup value is 0, blank cells never match, numbers match exactly.
      const target = value.isNull() ? NumberValueObject.create(0) : value
      if (!isWildcardText(target)) {
        const accept = (cell: BaseValueObject) => {
          if (cell.isNull()) return false
          if (cell.isNumber() && target.isNumber()) return Number(cell.getValue()) === Number(target.getValue())
          return (cell.isEqual(target) as BaseValueObject)?.getValue() === true
        }
        const found = findExact(searchArray, target, accept)
        if (found !== undefined) return found ? ordinal(searchArray as ArrayValueObject, found) : ErrorValueObject.create(ErrorType.NA)
      }
    }
    return stock(MatchBase, '_handleSingleObject', this, [value, searchArray, matchType])
  }
}

/** VLOOKUP and HLOOKUP find exact matches with BaseFunction.equalSearch. */
function fastEqualSearch(value: BaseValueObject, searchArray: ArrayValueObject, resultArray: ArrayValueObject, isFirst: boolean): BaseValueObject | undefined {
  if (!isFirst || !equalsSearchable(value) || !resultArray.isArray()) return undefined
  if (searchArray.getRowCount() !== resultArray.getRowCount() || searchArray.getColumnCount() !== resultArray.getColumnCount()) return undefined
  const found = findExact(searchArray, value, equalTo(value))
  if (found === undefined) return undefined
  // As pickRaw + _getOneFirstByRaw: the first matched cell of the result array, or #N/A.
  return (found && resultArray.get(found.row, found.column)) || ErrorValueObject.create(ErrorType.NA)
}

const VlookupBase = stockClass('VLOOKUP')
export class Vlookup extends VlookupBase {
  equalSearch(value: BaseValueObject, searchArray: ArrayValueObject, resultArray: ArrayValueObject, isFirst = true): BaseValueObject {
    return fastEqualSearch(value, searchArray, resultArray, isFirst) ?? stock<BaseValueObject>(VlookupBase, 'equalSearch', this, [value, searchArray, resultArray, isFirst])
  }
}

const HlookupBase = stockClass('HLOOKUP')
export class Hlookup extends HlookupBase {
  equalSearch(value: BaseValueObject, searchArray: ArrayValueObject, resultArray: ArrayValueObject, isFirst = true): BaseValueObject {
    return fastEqualSearch(value, searchArray, resultArray, isFirst) ?? stock<BaseValueObject>(HlookupBase, 'equalSearch', this, [value, searchArray, resultArray, isFirst])
  }
}
