/**
 * The finance templates, built in code as workbook snapshots (the same data a
 * `.sheet` file holds). Opened from Finance > Templates or the app bar's
 * "New from Template" as a new, unsaved workbook.
 */
import type { IWorkbookData } from '@univerjs/presets'
import type { TemplateInfo } from './builder'
import { buildDatedCashFlows, datedCashFlowsInfo } from './dated-cash-flows'
import { buildLoan, loanInfo } from './loan'
import { threeStatementInfo } from './three-statement-info'
import { compsInfo, dcfInfo, lboInfo } from './valuation-info'
import { portfolioInfo } from '../portfolio/info'

export type { TemplateInfo } from './builder'

export interface FinanceTemplate extends TemplateInfo {
  build(): Partial<IWorkbookData>
}

/**
 * Templates that are guided builders rather than fixed workbooks: the gallery opens a blank
 * workbook and then the builder's dialog (./catalog.ts `launchModelBuilder`).
 */
export interface FinanceBuilderTemplate extends TemplateInfo {
  builder: true
}

export const FINANCE_BUILDERS: FinanceBuilderTemplate[] = [threeStatementInfo, dcfInfo, compsInfo, lboInfo, portfolioInfo].map((info) => ({ ...info, builder: true as const }))

/** The blank workbook a builder starts in when opened from the gallery. */
export const blankWorkbook = (title: string): Partial<IWorkbookData> => ({
  name: title,
  sheetOrder: ['sheet1'],
  sheets: { sheet1: { id: 'sheet1', name: 'Sheet1', rowCount: 1000, columnCount: 26 } },
})

export const FINANCE_TEMPLATES: FinanceTemplate[] = [
  { ...loanInfo, build: buildLoan },
  { ...datedCashFlowsInfo, build: buildDatedCashFlows },
]

export function templateById(id: string): FinanceTemplate | undefined {
  return FINANCE_TEMPLATES.find((template) => template.id === id)
}
