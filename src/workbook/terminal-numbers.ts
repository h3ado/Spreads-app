/**
 * Terminal theme: numbers above zero are drawn green and numbers below zero red, as on a market data
 * terminal's quote screens. On screen only: a display-only `CELL_CONTENT` interceptor (like Show
 * Formulas, src/audit/show-formulas.ts), so the workbook, copies, exports and printing keep the cells'
 * own colours. A cell with its own font colour keeps it, and conditional formatting (which runs
 * after this, at a higher priority) still wins.
 */
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/preset-sheets-core'
import type { FUniver, ICellData, IDisposable, Injector, Nullable } from '@univerjs/presets'
import { InterceptorEffectEnum } from '@univerjs/presets'
import { onColorSchemeChange, themeVariant } from '../app/theme'

/** Up and down, chosen to read on black (about 9:1 and 5:1). */
export const TERMINAL_UP = '#2fd27a'
export const TERMINAL_DOWN = '#ff4d4d'

interface InterceptLocation {
  rawData: Nullable<ICellData>
  workbook: { getStyles(): { getStyleByCell(cell: Nullable<ICellData>): Nullable<{ cl?: { rgb?: string | null } | null }> } }
}

/** The colour a shown value gets in the Terminal theme, or null to leave it as it is. */
export function terminalNumberColor(value: unknown, ownColor: string | null | undefined): string | null {
  if (ownColor) return null
  if (typeof value !== 'number' || !Number.isFinite(value) || value === 0) return null
  return value > 0 ? TERMINAL_UP : TERMINAL_DOWN
}

export function installTerminalNumbers(injector: Injector, api: FUniver): IDisposable {
  let active = themeVariant() === 'terminal'
  let interceptor: IDisposable | null = null
  const attach = () => {
    if (interceptor || !injector.has(SheetInterceptorService)) return
    interceptor = injector.get(SheetInterceptorService).intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
      displayOnly: true,
      effect: InterceptorEffectEnum.Style,
      // Low: number formats and conditional formatting run after this and can override it.
      priority: 5,
      handler: (cell: Nullable<ICellData>, location: InterceptLocation, next: (cell: Nullable<ICellData>) => Nullable<ICellData>) => {
        const shown = next(cell)
        // Runs for every cell drawn while scrolling: the cheap tests first, the style lookup only
        // for a non-zero number.
        if (!active || !shown) return shown
        const value = shown.v
        if (typeof value !== 'number' || value === 0) return shown
        const own = location.workbook.getStyles().getStyleByCell(location.rawData)?.cl?.rgb
        const color = terminalNumberColor(value, own)
        if (!color) return shown
        const before = (shown as { interceptorStyle?: Record<string, unknown> }).interceptorStyle ?? {}
        return { ...shown, interceptorStyle: { cl: { rgb: color }, ...before } } as ICellData
      },
    } as never)
  }
  attach()
  // The sheets plugin may register its services with the first workbook.
  const created = api.addEvent(api.Event.WorkbookCreated, () => attach())
  const off = onColorSchemeChange(() => {
    const next = themeVariant() === 'terminal'
    if (next === active) return
    active = next
    try {
      ;(api.getActiveWorkbook()?.getActiveSheet() as { refreshCanvas?: () => void } | undefined)?.refreshCanvas?.()
    } catch {
      // No grid on screen.
    }
  })
  return {
    dispose: () => {
      off()
      created.dispose()
      interceptor?.dispose()
    },
  }
}
