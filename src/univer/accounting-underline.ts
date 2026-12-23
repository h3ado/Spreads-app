/**
 * Excel's double accounting underline, drawn as two lines. Univer has the kind
 * (TextDecoration.DOUBLE_ACCOUNTING) but its cell renderer draws two lines for DOUBLE only.
 */
import { Text } from '@univerjs/engine-render'
import { TextDecoration } from '@univerjs/presets'

export function installAccountingUnderline(): void {
  const text = Text as unknown as { _isDouble: (kind: number) => boolean }
  const isDouble = text._isDouble
  if (typeof isDouble === 'function') text._isDouble = (kind) => kind === TextDecoration.DOUBLE_ACCOUNTING || isDouble.call(text, kind)
}
