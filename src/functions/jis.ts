import type { BaseValueObject } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { broadcast, describe, FunctionType, text, toText } from './helpers'

const HALF_KATAKANA = '｡｢｣､･ｦｧｨｩｪｫｬｭｮｯｰｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜﾝ'
const FULL_KATAKANA = '。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン'
// Half-width kana followed by a voicing mark combine into one full-width character.
const VOICED: Record<string, string> = {
  ｶ: 'ガ', ｷ: 'ギ', ｸ: 'グ', ｹ: 'ゲ', ｺ: 'ゴ', ｻ: 'ザ', ｼ: 'ジ', ｽ: 'ズ', ｾ: 'ゼ', ｿ: 'ゾ', ﾀ: 'ダ', ﾁ: 'ヂ', ﾂ: 'ヅ', ﾃ: 'デ', ﾄ: 'ド',
  ﾊ: 'バ', ﾋ: 'ビ', ﾌ: 'ブ', ﾍ: 'ベ', ﾎ: 'ボ', ｳ: 'ヴ', ﾜ: 'ヷ', ｦ: 'ヺ',
}
const SEMI_VOICED: Record<string, string> = { ﾊ: 'パ', ﾋ: 'ピ', ﾌ: 'プ', ﾍ: 'ペ', ﾎ: 'ポ' }

/** Half-width (single-byte) characters to their full-width (double-byte) forms. Exported for tests. */
export function toFullWidth(value: string): string {
  let out = ''
  for (let i = 0; i < value.length; i++) {
    const ch = value[i]
    const next = value[i + 1]
    if (next === 'ﾞ' && VOICED[ch]) {
      out += VOICED[ch]
      i++
    } else if (next === 'ﾟ' && SEMI_VOICED[ch]) {
      out += SEMI_VOICED[ch]
      i++
    } else if (ch === ' ') out += '　'
    else if (ch >= '!' && ch <= '~') out += String.fromCharCode(ch.charCodeAt(0) + 0xfee0)
    else if (ch === 'ﾞ') out += '゛'
    else if (ch === 'ﾟ') out += '゜'
    else {
      const kana = HALF_KATAKANA.indexOf(ch)
      out += kana >= 0 ? FULL_KATAKANA[kana] : ch
    }
  }
  return out
}

/** JIS(text): half-width letters, digits and katakana become full-width. The inverse of ASC. */
export class Jis extends BaseFunction {
  override minParams = 1
  override maxParams = 1

  override calculate(value: BaseValueObject): BaseValueObject {
    return broadcast([value], (cell) => {
      const raw = toText(cell)
      return typeof raw === 'string' ? text(toFullWidth(raw)) : raw
    })
  }
}

export const jisDescription = describe(
  'JIS',
  FunctionType.Text,
  'Changes half-width (single-byte) characters to full-width (double-byte) characters.',
  [['text', 'The text or a reference to a cell that contains the text to change.', '"ｴｸｾﾙ"']],
)
