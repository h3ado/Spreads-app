import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { describe, FunctionType, scalar, text } from './helpers'

/**
 * PHONETIC(reference): the furigana (phonetic guide) stored with Japanese text.
 * Cells here carry no furigana, and for text without it Excel returns the text
 * itself, which is what this does. Numbers and logicals have no phonetic text.
 */
export class Phonetic extends BaseFunction {
  override minParams = 1
  override maxParams = 1

  override calculate(reference: BaseValueObject): BaseValueObject {
    // For a range Excel reads the upper-left cell only.
    const value = scalar(reference as FunctionVariantType)
    if (value.isError()) return value
    return text(value.isString() ? String(value.getValue()) : '')
  }
}

export const phoneticDescription = describe(
  'PHONETIC',
  FunctionType.Text,
  'Extracts the phonetic (furigana) characters from a text string.',
  [['reference', 'A text string or a reference to a cell. Text without furigana is returned unchanged.', 'A1']],
)
