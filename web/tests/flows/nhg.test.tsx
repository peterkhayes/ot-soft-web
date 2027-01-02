import { beforeEach, expect, test } from 'vitest'
import { page } from 'vitest/browser'

import { resetGlaSession } from '../../src/forms/gla/settings'
import { resetNhgSession } from '../../src/forms/nhg/settings'
import {
  answerMsgBox,
  chooseMenu,
  downloadFolder,
  renderApp,
  selectFramework,
  viewerText,
  viewResults,
  waitForDone,
} from '../helpers'

beforeEach(() => {
  resetNhgSession()
  resetGlaSession()
})

/** Choose Noisy Harmonic Grammar and click Rank; returns the NHG window. */
async function openNhgWindow() {
  await selectFramework('Noisy Harmonic Grammar')
  await page.getByRole('button', { name: 'Compute weights for TinyIllustrativeFile.txt' }).click()
  const window = page.getByTestId('nhg-window')
  await expect
    .element(window.getByText('OTSoft 2.7 - Noisy Harmonic Grammar - TinyIllustrativeFile.txt'))
    .toBeVisible()
  return window
}

test('NHG: set options, run, and view the results', async () => {
  const { downloads } = await renderApp()
  const window = await openNhgWindow()

  // The schedule boxes show the remembered settings (those VB6 OTSoft ships with).
  const cycles = window.getByRole('textbox', { name: 'Number of times to go through forms' })
  const testTrials = window.getByRole('textbox', { name: 'Number of times to test grammar' })
  await expect.element(cycles).toHaveValue('1000000')
  await cycles.fill('5000')
  await testTrials.fill('2000')

  // "Include noise even in cells…" shows only with "Apply noise after multiplication…".
  const zeroCells = window.getByText('Include noise even in cells that have no violation')
  const afterMultiplication = window.getByText(
    'Apply noise after multiplication of weights by violations',
  )
  await expect.element(zeroCells).not.toBeInTheDocument()
  await afterMultiplication.click()
  await expect.element(zeroCells).toBeVisible()
  await afterMultiplication.click()
  await expect.element(zeroCells).not.toBeInTheDocument()

  await chooseMenu('Options', 'Print file with history of ranking values')
  await window.getByRole('button', { name: 'Run Noisy HG' }).click()

  await waitForDone()
  await expect.element(window).not.toBeInTheDocument()
  await viewResults()
  expect(viewerText()).toContain(
    'Result of Applying Noisy Harmonic Grammar to TinyIllustrativeFile.txt',
  )
  expect(viewerText()).toContain('Weights Found')

  const folder = await downloadFolder(downloads, 'FilesForTinyIllustrativeFile')
  expect([...folder.keys()].sort()).toEqual(
    [
      'TinyIllustrativeFileDraftOutput.txt',
      'TinyIllustrativeFileHistory.xls',
      'TinyIllustrativeFileMostRecentWeights.txt',
      'TinyIllustrativeFileTabbedOutput.txt',
    ].map((name) => `FilesForTinyIllustrativeFile/${name}`),
  )

  // The run's values are remembered for the next window.
  await chooseMenu('Return to main menu')
  await openNhgWindow()
  await expect.element(cycles).toHaveValue('5000')
})

test('NHG: menus, file editors, and VB6 quirks', async () => {
  await renderApp()
  const window = await openNhgWindow()

  await chooseMenu('Initial rankings', 'Use results of previous run as initial weights')
  await answerMsgBox("Sorry, I can't find the file that stores the weights from the previous run.")

  // A new initial-weights file starts from VB6's template and is then in effect.
  await chooseMenu('Initial rankings', 'Edit file for fully customized initial weights')
  const editor = page.getByTestId('file-editor')
  await expect
    .element(editor.getByRole('textbox', { name: 'TinyIllustrativeFileInitialRankings.txt' }))
    .toHaveValue('*NoOns\t100\n*Coda\t100\nMax\t100\nDep\t100\n')
  await editor.getByRole('button', { name: 'Save' }).click()
  await expect.element(window.getByText('Using customized initial weights from file')).toBeVisible()

  // The custom schedule replaces the schedule boxes' values.
  const cycles = window.getByRole('textbox', { name: 'Number of times to go through forms' })
  await chooseMenu('Learning schedule', 'Edit file with custom learning schedule')
  await expect
    .element(
      editor.getByRole('textbox', { name: 'TinyIllustrativeFileCustomLearningSchedule.txt' }),
    )
    .toHaveValue(
      'Trials\tPlastMark\tPlastFaith\n15000\t2\t2\t2\t2\n15000\t.2\t.2\t2\t2\n15000\t.02\t.02\t2\t2\n15000\t.002\t.002\t2\t2\n',
    )
  await editor.getByRole('button', { name: 'Cancel' }).click()
  await expect.element(cycles).toHaveValue('(cust.)')
  await expect.element(window.getByText('Customized learning schedule in effect')).toBeVisible()
  await chooseMenu('Learning schedule', 'Use custom learning schedule from file')
  await expect.element(cycles).toHaveValue('1000000')

  // Exponential NHG refuses a high upper plasticity, and the button loses its access key.
  await window.getByText('Employ Exponential HNG').click()
  await window.getByRole('textbox').nth(1).fill('2')
  await window.getByRole('button', { name: 'Run Noisy HG' }).click()
  await answerMsgBox(
    'Caution:  for Exponential Noisy Harmony Grammar, it may produce aberrant results to use an upper plasticity value as high as 2. I suggest you terminate this run and enter a value no higher than 0.1, then click the Run button again.',
  )
  await expect.element(window.getByRole('button', { name: 'Run', exact: true })).toBeVisible()

  // Unchecking "Resolve ties by skipping trial" disables it instead (VB6 default property).
  const resolveTies = page.getByRole('menuitemcheckbox', { name: 'Resolve ties by skipping trial' })
  await chooseMenu('Options', 'Resolve ties by skipping trial')
  await chooseMenu('Options', 'Resolve ties by skipping trial')
  await chooseMenu('Options')
  await expect.element(resolveTies).toHaveAttribute('aria-checked', 'true')
  await expect.element(resolveTies).toHaveAttribute('aria-disabled', 'true')
})

test('NHG: the progress box shows the current weights until Cancel', async () => {
  await renderApp()
  const window = await openNhgWindow()
  await window
    .getByRole('textbox', { name: 'Number of times to go through forms' })
    .fill('100000000')
  await window.getByRole('button', { name: 'Run Noisy HG' }).click()
  const progress = window.getByTestId('nhg-progress')
  // VB6 `NoisyHarmonicGrammarReportProgress`: the total is one short.
  await expect.element(progress).toHaveTextContent(/Completed learning cycle # \d+ \/ 99999999 /)
  await expect.element(progress).toHaveTextContent(/Current weights:\s+\d+\.\d{3}\s+\*No Onset/)
  await window.getByRole('button', { name: 'Cancel', exact: true }).click()
  await expect.element(progress).toHaveTextContent('Learning Cancelled.')
})
