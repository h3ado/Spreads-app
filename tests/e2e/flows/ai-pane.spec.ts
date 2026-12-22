import { expect, ribbon, ribbonMenu, select, setValues, test } from '../fixtures'

/**
 * The Assistant pane's own controls (fake provider, AI_FAKE=1): the empty state's action cards,
 * the Actions menu and the settings readout in the dock, Escape closing a popup before the
 * sidebar, the proposal card's buttons and focus, and the layout at two widths.
 */
const SIDEBAR = 'section[data-u-comp=sidebar][aria-expanded=true]'

test('AI pane: action cards, the Actions menu, prompt starters and the settings readout', async ({ app: page }) => {
  await ribbon(page, 'Start', 'ai-assistant.toggle')
  const panel = page.locator(SIDEBAR)
  await expect(panel.locator('header')).toContainText('Assistant')
  await expect(panel.locator('header')).toHaveCount(1)
  await expect(panel.getByRole('group', { name: 'Guided actions' }).getByRole('button')).toHaveCount(8)
  await expect(panel.getByRole('button', { name: 'Send' })).toBeDisabled()
  await expect(panel.getByRole('button', { name: 'New conversation' })).toBeDisabled()
  // The empty state reads from its top.
  expect(await panel.locator('> section').evaluate((el) => el.scrollTop)).toBe(0)

  // Actions: eight guided actions and six prompt starters. Escape closes the menu, not the sidebar.
  const actions = panel.getByRole('button', { name: 'Actions' })
  await actions.click()
  const menu = panel.getByRole('menu', { name: 'Actions' })
  await expect(menu.getByRole('menuitem')).toHaveCount(14)
  await expect(menu.getByRole('menuitem').first()).toBeFocused()
  await page.keyboard.press('ArrowUp')
  await expect(menu.getByRole('menuitem').last()).toBeFocused()
  await page.keyboard.press('Escape')
  await expect(menu).toHaveCount(0)
  await expect(panel).toBeVisible()
  await expect(actions).toBeFocused()

  // A prompt starter fills the message box and sends nothing.
  await actions.click()
  await menu.getByRole('menuitem', { name: 'Summarise this table' }).click()
  await expect(menu).toHaveCount(0)
  const box = panel.getByLabel('Message to Claude')
  await expect(box).toHaveValue(/^Summarise the table/)
  await expect(box).toBeFocused()
  await expect(panel.locator('.ai-msg--user')).toHaveCount(0)
  await expect(panel.getByRole('button', { name: 'Send' })).toBeEnabled()
  await box.fill('')

  // The readout opens the options: Effort and Auto-apply.
  const readout = panel.getByRole('button', { name: /Effort: Medium/ })
  await expect(readout).toContainText('Auto-apply off')
  await readout.click()
  const options = panel.getByRole('group', { name: 'Assistant options' })
  await options.getByRole('radio', { name: 'High' }).click()
  await expect(panel.getByRole('button', { name: /Effort: High/ })).toBeVisible()
  await expect(panel.locator('.ai-empty')).toContainText('Every change is shown here for your approval')
  await options.getByRole('switch', { name: 'Auto-apply' }).check()
  await expect(panel.getByRole('button', { name: /Effort: High/ })).toContainText('Auto-apply on')
  await expect(panel.locator('.ai-empty')).toContainText('Auto-apply is on')
  await options.getByRole('switch', { name: 'Auto-apply' }).uncheck()
  await page.keyboard.press('Escape')
  await expect(options).toHaveCount(0)
  await expect(panel).toBeVisible()

  // With focus on a dock button and no popup open, Escape closes the sidebar as before.
  await page.keyboard.press('Escape')
  await expect(page.locator(SIDEBAR)).toHaveCount(0)
})

test('AI pane: a proposal fills the button that matches the ticks, keeps focus in the pane, and Escape in the note keeps the pane', async ({ app: page }) => {
  await ribbonMenu(page, 'Start', 'ai-assistant.actions', /^Build a model/)
  const panel = page.locator(SIDEBAR)
  const form = panel.locator('.ai-build')
  await expect(form).toBeInViewport()
  await form.locator('textarea').fill('A five-year unit sales forecast with price, cost and growth inputs')
  await form.getByRole('button', { name: 'Plan and build' }).click()

  const card = panel.locator('.ai-proposal--pending')
  const applyAll = panel.getByRole('button', { name: 'Apply all' })
  await expect(applyAll).toHaveCount(1, { timeout: 30_000 })
  await expect(applyAll).toHaveClass(/ai-primary/)
  await expect(card.locator('.ai-chip')).toContainText('Waiting for your approval')

  const ticks = card.getByRole('checkbox')
  // The build is several changes. Some but not all ticked: "Apply selected" is the filled button.
  expect(await ticks.count()).toBeGreaterThan(1)
  await ticks.first().uncheck()
  await expect(card.getByRole('button', { name: 'Apply selected' })).toHaveClass(/ai-primary/)
  await expect(applyAll).toHaveCount(1)
  await expect(applyAll).not.toHaveClass(/ai-primary/)
  await ticks.first().check()
  await expect(card.getByRole('button', { name: 'Apply selected' })).toHaveCount(0)

  // Escape typed in the note field does not close the pane.
  const note = card.getByLabel('Note for Claude if you reject')
  await note.fill('not yet')
  await note.press('Escape')
  await expect(panel).toBeVisible()
  await note.fill('')

  await applyAll.click()
  await expect(applyAll).toHaveCount(0, { timeout: 30_000 })
  const decided = panel.locator('.ai-proposal').first()
  await expect(decided.locator('.ai-chip')).toContainText('Applied')
  // Focus is not dropped on the page when the card's buttons go: it is on the card's status or back in the message box.
  expect(await page.evaluate(() => !!document.activeElement?.closest('.ai-proposal, .ai-input'))).toBe(true)
  await expect(panel.locator('.ai-chat')).toHaveAttribute('data-busy', 'false', { timeout: 30_000 })
})

test('AI pane: an audit keeps Actions and End audit in its footer, a form opens in view, and nothing scrolls sideways at 280 or 380 px', async ({ app: page }) => {
  await setValues(page, 'A1', [['Revenue', 100, 120, 130], ['Cost', 60, 70, 80], ['Profit', '=B1-B2', 45, '=D1-D2'], ['Total profit', '=SUM(B3:D3)']])
  await select(page, 'B4')
  await ribbon(page, 'Formulas', 'ai-assistant.explain-number')
  const panel = page.locator(SIDEBAR)
  await expect(panel.locator('.ai-msg--assistant').last()).toContainText('It ultimately depends on the inputs', { timeout: 30_000 })
  await expect(panel.locator('.ai-chat')).toHaveAttribute('data-busy', 'false', { timeout: 30_000 })

  const fits = async (label: string) => {
    const { overflow, composerBelow } = await panel.evaluate((side) => {
      const scroller = side.querySelector(':scope > section') as HTMLElement
      const dock = side.querySelector('.ai-composer, .ai-task-footer') as HTMLElement
      return { overflow: scroller.scrollWidth - scroller.clientWidth, composerBelow: dock.getBoundingClientRect().bottom - side.getBoundingClientRect().bottom }
    })
    expect(overflow, `${label}: sideways scroll`).toBeLessThanOrEqual(0)
    expect(composerBelow, `${label}: dock inside the sidebar`).toBeLessThanOrEqual(1)
  }
  for (const width of [280, 380]) {
    await panel.evaluate((side, w) => { (side as HTMLElement).style.width = `${w}px` }, width)
    await fits(`answer at ${width}px`)
  }

  await ribbon(page, 'Formulas', 'ai-assistant.audit-model')
  const apply = panel.getByRole('button', { name: 'Apply all' })
  await expect(apply).toHaveCount(1, { timeout: 30_000 })
  await apply.click()
  await expect(panel.getByLabel('Audit report')).toBeVisible({ timeout: 30_000 })
  const footer = panel.locator('.ai-task-footer')
  await expect(footer.getByRole('button', { name: 'End audit' })).toHaveCount(1)
  await expect(panel.getByRole('button', { name: 'End audit' })).toHaveCount(1)
  await expect(panel.locator('.ai-task .ai-chip').first()).toHaveText('Done')
  for (const width of [280, 380]) {
    await panel.evaluate((side, w) => { (side as HTMLElement).style.width = `${w}px` }, width)
    await fits(`audit report at ${width}px`)
  }

  // The Actions menu is in the footer too (no prompt starters without a message box).
  await footer.getByRole('button', { name: 'Actions' }).click()
  const menu = panel.getByRole('menu', { name: 'Actions' })
  await expect(menu.getByRole('menuitem')).toHaveCount(8)
  await menu.getByRole('menuitem', { name: /^Run a task/ }).click()
  await expect(panel.locator('.ai-task-form')).toBeInViewport()
  await expect(panel.getByLabel('Task description')).toBeFocused()
  await page.keyboard.press('Escape')
  await expect(panel.locator('.ai-task-form')).toHaveCount(0)
  await expect(panel).toBeVisible()
})
