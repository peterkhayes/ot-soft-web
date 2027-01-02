import { expect, test } from 'vitest'
import { page } from 'vitest/browser'

import { answerMsgBox, chooseMenu, renderApp } from '../helpers'

test('About OTSoft opens, and Acknowledgments shows its message', async () => {
  await renderApp()
  await chooseMenu('Help', 'About OTSoft')
  const about = page.getByTestId('about-window')
  await expect.element(about.getByText(/OTSoft is a freeware program/)).toBeVisible()
  await about.getByRole('button', { name: 'Acknowledgments', exact: true }).click()
  await answerMsgBox(/Taesun Moon for some clever debugging/)
  await about.getByRole('button', { name: 'Close', exact: true }).click()
  await expect.element(about).not.toBeInTheDocument()
})

test('Draft print with no run yet reports the missing file', async () => {
  await renderApp()
  await chooseMenu('Print', 'Draft print (Microsoft Word not needed)')
  await page.getByRole('button', { name: 'Print draft output for the current file' }).click()
  await answerMsgBox(
    "Sorry, I can't find the file needed to draft-print your results, FilesForTinyIllustrativeFile/TinyIllustrativeFileDraftOutput.txt.  Click OK to continue.",
  )
})
