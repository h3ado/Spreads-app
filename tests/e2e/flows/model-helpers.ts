import type { Page } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { expect } from '../fixtures'

/** Opens a fixture of tests/fixtures/models (made by tests/fixtures/make-model-fixtures.mjs) through Open. */
export async function openFixture(page: Page, name: string): Promise<void> {
  const chooserPromise = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: 'Open', exact: true }).click()
  await (await chooserPromise).setFiles(fileURLToPath(new URL(`../../fixtures/models/${name}`, import.meta.url)))
  await expect(page.locator('.app-bar__name')).toHaveText(name.replace(/\.\w+$/, ''))
}
