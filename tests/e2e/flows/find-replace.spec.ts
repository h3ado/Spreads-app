import { cellValues, expect, ribbonMenu, setValues, test } from '../fixtures'

test('Find & Replace finds matches and replaces every one', async ({ app: page }) => {
  await setValues(page, 'A1', [['apple pie'], ['banana'], ['apple tart'], ['cherry']])
  await ribbonMenu(page, 'Home', 'xl.find-select', 'Find…')
  const dialog = page.getByRole('dialog', { name: 'Find' })
  await expect(dialog).toBeVisible()
  await dialog.getByPlaceholder('Find').fill('apple')
  // The pager counts the matches.
  await expect(dialog.locator('[data-u-comp=pager]')).toContainText('2')

  await dialog.getByRole('button', { name: /Advanced Searching/ }).click()
  // The same dialog grows a Replace field and buttons.
  const replace = page.getByRole('dialog').filter({ has: page.locator('[data-u-comp=find-replace-dialog]') })
  await replace.getByRole('textbox', { name: 'Input Replace String' }).fill('plum')
  await replace.getByRole('button', { name: 'Replace All', exact: true }).click()
  const confirm = page.getByRole('dialog', { name: 'Are you sure to replace all matches?' })
  await confirm.getByRole('button', { name: 'OK' }).click()
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([['plum pie'], ['banana'], ['plum tart'], ['cherry']])
  await replace.getByRole('button', { name: 'Close', exact: true }).click()
  await expect(replace).toBeHidden()
})
