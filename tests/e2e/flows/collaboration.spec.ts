import type { Page } from '@playwright/test'
import { expect, expectCell, openUser, test, typeInCell } from '../fixtures'

/** Signs in as a guest in the collaboration dialog that is open (or about to open). */
async function signInAsGuest(page: Page, name: string) {
  const signIn = page.getByRole('dialog', { name: 'Sign in to collaborate' })
  await expect(signIn).toBeVisible()
  await signIn.getByLabel('Name').fill(name)
  await signIn.getByRole('button', { name: 'Continue' }).click()
  await expect(signIn).toBeHidden()
}

/** Makes a share link of the given role from the owner's Share dialog and returns it. */
async function createLink(page: Page, role: 'edit' | 'view'): Promise<string> {
  await page.getByRole('button', { name: 'Share…' }).click()
  const share = page.getByRole('dialog', { name: /^Share “/ })
  await expect(share).toBeVisible()
  await share.getByLabel('Link role').selectOption(role)
  await share.getByRole('button', { name: 'Create link' }).click()
  const link = await share.getByTestId('collab-link').inputValue()
  await share.getByRole('button', { name: 'Done' }).click()
  expect(link).toMatch(/#share=/)
  return link
}

/** The same link opened from the other origin, so the second browser is a different user. */
const onOtherOrigin = (link: string) => link.replace('//localhost:', '//127.0.0.1:')

test('collaboration: two users share a workbook and see each other’s edits; a view link refuses edits', async ({ app: ann, browser }) => {
  test.setTimeout(150_000)
  await typeInCell(ann, 'A1', 'Budget')

  // Ann shares the open workbook.
  await ann.getByRole('button', { name: 'Share…' }).click()
  await signInAsGuest(ann, 'Ann')
  const shareNew = ann.getByRole('dialog', { name: 'Share workbook' })
  await expect(shareNew).toBeVisible()
  await shareNew.getByLabel('Shared workbook name').fill('Team budget')
  await shareNew.getByRole('button', { name: 'Share', exact: true }).click()
  // Once shared the dialog turns into the link manager.
  const manage = ann.getByRole('dialog', { name: 'Share “Team budget”' })
  await expect(manage).toBeVisible()
  await manage.getByRole('button', { name: 'Done' }).click()
  await expect(ann.getByTestId('collab-status')).toHaveText(/Connected/)
  await expectCell(ann, 'A1', 'Budget')

  const editLink = await createLink(ann, 'edit')
  const viewLink = await createLink(ann, 'view')
  const origin = new URL(onOtherOrigin(editLink)).origin

  // Bob opens the edit link from 127.0.0.1 (a different origin, so different cookies).
  const bob = await openUser(browser, origin, new URL(onOtherOrigin(editLink)).pathname + new URL(editLink).hash)
  try {
    await signInAsGuest(bob.page, 'Bob')
    await expect(bob.page.getByTestId('collab-status')).toHaveText(/Connected/)
    await expectCell(bob.page, 'A1', 'Budget')

    await typeInCell(bob.page, 'B2', '42')
    await expectCell(ann, 'B2', 42)
    await typeInCell(ann, 'C3', '=B2*2')
    await expectCell(bob.page, 'C3', 84)
    // Each sees the other in the people list.
    await expect(ann.getByLabel('People in this workbook')).toContainText('B')
  } finally {
    bob.problems.assertClean('second user')
    await bob.context.close()
  }

  // Cy opens the view link: the workbook shows, but edits are refused.
  const cy = await openUser(browser, origin, new URL(onOtherOrigin(viewLink)).pathname + new URL(viewLink).hash)
  try {
    await signInAsGuest(cy.page, 'Cy')
    await expectCell(cy.page, 'C3', 84)
    await expect(cy.page.locator('.cb-bar')).toContainText(/View only/)
    await typeInCell(cy.page, 'D4', 'not allowed')
    await expectCell(cy.page, 'D4', null)
    // Ann never receives it.
    await ann.waitForTimeout(500)
    await expectCell(ann, 'D4', null)
  } finally {
    cy.problems.assertClean('view-only user')
    await cy.context.close()
  }
})
