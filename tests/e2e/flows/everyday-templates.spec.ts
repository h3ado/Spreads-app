import { test } from '../fixtures'
import { expectTemplateClean } from './template-helpers'

/**
 * Every template built in code opens from the gallery with every formula computed, nothing for
 * the background error checks to flag (no "omits adjacent cells", no "inconsistent formula")
 * and no sample value that breaks its own dropdown: see expectTemplateClean. The Personal and
 * Business groups' later templates have their own specs (personal-templates, business-templates).
 */
const GROUPS: Record<string, string[]> = {
  'General, with the first Personal and Business templates': ['Expense report', 'Weekly timesheet', 'Net worth', 'Savings goals', 'Debt payoff planner', 'Habit tracker', 'Inventory', 'Sales pipeline', 'Break-even analysis', 'Functions', 'Tutorial: functions and shortcuts'],
  Calculators: ['Compound interest', 'Loan comparison', 'Tip and bill splitter', 'Unit converter', 'Date calculator', 'Percentage calculator'],
  School: ['Grade book', 'Assignment tracker', 'GPA calculator', 'Final grade calculator', 'Class timetable', 'Exam study planner', 'Attendance register'],
  Investing: ['Stock analysis', 'Option pricer', 'Bond calculator', 'Portfolio risk and return', 'Retirement planner', 'Portfolio rebalancing', 'Trading journal', 'Dividend planner'],
}

for (const [group, titles] of Object.entries(GROUPS)) {
  test(`templates open clean: ${group}`, async ({ app: page }) => {
    test.setTimeout(180_000)
    page.on('dialog', (dialog) => void dialog.accept())
    for (const title of titles) await expectTemplateClean(page, title)
  })
}
