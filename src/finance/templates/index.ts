/**
 * The finance templates, built in code as workbook snapshots (the same data a
 * `.sheet` file holds). Opened from Finance > Templates or the app bar's
 * "New from Template" as a new, unsaved workbook.
 */
import type { IWorkbookData } from '@univerjs/presets'
import type { TemplateInfo } from './builder'
import { buildDatedCashFlows, datedCashFlowsInfo } from './dated-cash-flows'
import { buildDcf, dcfInfo } from './dcf'
import { buildLbo, lboInfo } from './lbo'
import { buildLoan, loanInfo } from './loan'
import { buildThreeStatement, threeStatementInfo } from './three-statement'

export type { TemplateInfo } from './builder'

export interface FinanceTemplate extends TemplateInfo {
  build(): Partial<IWorkbookData>
}

export const FINANCE_TEMPLATES: FinanceTemplate[] = [
  { ...dcfInfo, build: buildDcf },
  { ...lboInfo, build: buildLbo },
  { ...threeStatementInfo, build: buildThreeStatement },
  { ...loanInfo, build: buildLoan },
  { ...datedCashFlowsInfo, build: buildDatedCashFlows },
]

export function templateById(id: string): FinanceTemplate | undefined {
  return FINANCE_TEMPLATES.find((template) => template.id === id)
}
