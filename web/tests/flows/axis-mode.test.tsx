import { expect, test } from 'vitest'
import { page } from 'vitest/browser'

import { rankClassical, renderApp, viewerText, viewResults } from '../helpers'

test('Options for crowded tableaux: "Switch axes for all tableaux" is the default', async () => {
  await renderApp()
  await expect
    .element(page.getByRole('radio', { name: 'Switch axes for all tableaux' }))
    .toBeChecked()
})

test('Options for crowded tableaux: the choice changes the tableaux in the results', async () => {
  await renderApp()
  await rankClassical()
  await viewResults()
  const switched = viewerText()

  await page.getByRole('menuitem', { name: 'Return to main menu' }).click()
  await page.getByRole('radio', { name: 'Never switch axes' }).click()
  await rankClassical()
  await viewResults()
  const unswitched = viewerText()

  // Switched tableaux list constraints down the side, unswitched ones across the top.
  expect(switched).toContain('*NoOns |')
  expect(unswitched).not.toContain('*NoOns |')
})
