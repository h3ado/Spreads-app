import type { ArrayValueObject, BaseValueObject } from '@univerjs/engine-formula'
import { ErrorType, ErrorValueObject } from '@univerjs/engine-formula'
import { builtin } from './builtin'

/**
 * XMATCH, corrected: search_mode -2 (binary search over a descending array) is one of Excel's
 * four search modes, but Univer 1.6.3's argument check accepts only -1, 1 and 2, so
 * `=XMATCH(30,{50,40,30,20,10},0,-2)` is #VALUE! instead of 3. Its search code already handles
 * -2 (XLOOKUP uses it), so only the check is widened here; every other argument goes through
 * Univer's own handling. The fast lookups (src/functions/fast/lookups.ts) extend this class.
 */
type Internals = {
  _getResult(lookupValue: BaseValueObject, lookupArray: BaseValueObject, matchMode: number, searchMode: number): BaseValueObject
  _handleSingleObject(lookupValue: BaseValueObject, lookupArray: BaseValueObject, matchMode: BaseValueObject, searchMode: BaseValueObject): BaseValueObject
}

const asNumber = (value: BaseValueObject): BaseValueObject =>
  value.isString() || value.isBoolean() || value.isNull() ? (value as unknown as { convertToNumberObjectValue(): BaseValueObject }).convertToNumberObjectValue() : value

const XmatchBase = builtin('XMATCH') as unknown as new (...args: ConstructorParameters<ReturnType<typeof builtin>>) => InstanceType<ReturnType<typeof builtin>> & Internals

export class Xmatch extends XmatchBase {
  override _handleSingleObject(lookupValue: BaseValueObject, lookupArray: BaseValueObject, matchMode: BaseValueObject, searchMode: BaseValueObject): BaseValueObject {
    const search = asNumber(searchMode)
    if (search.isError() || Number(search.getValue()) !== -2) return super._handleSingleObject(lookupValue, lookupArray, matchMode, searchMode)
    const rows = lookupArray.isArray() ? (lookupArray as ArrayValueObject).getRowCount() : 1
    const columns = lookupArray.isArray() ? (lookupArray as ArrayValueObject).getColumnCount() : 1
    if (rows !== 1 && columns !== 1) return ErrorValueObject.create(ErrorType.VALUE)
    const match = asNumber(matchMode)
    if (match.isError()) return match
    const matchValue = Number(match.getValue())
    if (![-1, 0, 1, 2].includes(matchValue)) return ErrorValueObject.create(ErrorType.VALUE)
    return this._getResult(lookupValue, lookupArray, matchValue, -2)
  }
}
