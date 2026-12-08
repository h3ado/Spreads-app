import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { describe, FunctionType, logical, omitted } from './helpers'

/**
 * ISOMITTED(argument): whether a LAMBDA parameter was left out by the caller.
 *
 * Works for a parameter passed empty, `LAMBDA(x,y,ISOMITTED(y))(1,)` is TRUE.
 * A reference to an empty cell is a value that was passed, so it is FALSE, which
 * is why this asks the engine for references instead of their values.
 *
 * A call that drops trailing arguments altogether, `LAMBDA(x,y,ISOMITTED(y))(1)`,
 * is rejected by Univer's LAMBDA before the body (and so this function) runs.
 * rewrite.ts writes the missing arguments out as empty ones before the engine
 * sees the formula, so that call is TRUE here as in Excel. The one case left is
 * a LAMBDA stored as a defined name, whose calls are not rewritten.
 */
export class IsOmitted extends BaseFunction {
  override minParams = 1
  override maxParams = 1
  override needsReferenceObject = true

  override calculate(argument: BaseValueObject): BaseValueObject {
    return logical(omitted(argument as FunctionVariantType))
  }
}

export const isOmittedDescription = describe(
  'ISOMITTED',
  FunctionType.Information,
  'Checks whether a value in a LAMBDA is missing, and returns TRUE or FALSE.',
  [['argument', 'The LAMBDA parameter to test.', 'y']],
  'Checks whether a value in a LAMBDA is missing. Pass the parameter empty to omit it, as in LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(1,).',
)
