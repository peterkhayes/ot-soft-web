import { beforeEach, expect, test } from 'vitest'
import { page } from 'vitest/browser'

import {
  GLA_SETTINGS_STORAGE_KEY,
  type GlaSettings,
  resetGlaSession,
} from '../../src/forms/gla/settings'
import {
  answerMsgBox,
  chooseMenu,
  clickRank,
  downloadFolder,
  renderApp,
  selectFramework,
  viewerText,
  viewResults,
  waitForDone,
} from '../helpers'

const FOLDER = 'FilesForTinyIllustrativeFile'
const file = (name: string) => `${FOLDER}/TinyIllustrativeFile${name}`
const INITIAL_VALUES_MENU = 'Initial ranking values/weights'

beforeEach(() => resetGlaSession())

/** Remembered settings, as if saved by an earlier session (short runs keep the tests fast). */
function rememberSettings(settings: Partial<GlaSettings> = { cycles: 2000, testTrials: 500 }) {
  localStorage.setItem(GLA_SETTINGS_STORAGE_KEY, JSON.stringify(settings))
}

/** Choose a framework on the main window and click Rank, which opens the GLA window. */
async function openGla(framework = 'Stochastic OT') {
  await selectFramework(framework)
  await clickRank()
  const gla = page.getByTestId('gla-window')
  await expect.element(gla).toBeVisible()
  return gla
}

async function run() {
  await page.getByTestId('gla-window').getByRole('button', { name: 'Run', exact: true }).click()
}

/** The text of a file in the editor window, then Save (with `text` typed in, if given). */
async function saveEditedFile(fileName: string, text?: string): Promise<string> {
  const editor = page.getByTestId('file-editor')
  await expect.element(editor.getByText(fileName, { exact: true })).toBeVisible()
  const box = editor.getByRole('textbox', { name: fileName })
  const shown = (box.element() as HTMLTextAreaElement).value
  if (text !== undefined) await box.fill(text)
  await editor.getByRole('button', { name: 'Save' }).click()
  await expect.element(editor).not.toBeInTheDocument()
  return shown
}

/** Open a menu, run `check` while it is open, then close it. */
async function inMenu(menu: string, check: () => Promise<unknown>) {
  await chooseMenu(menu)
  await check()
  await page.getByRole('menuitem', { name: menu, exact: true }).last().click()
}

async function expectChecked(menu: string, item: string, checked: boolean) {
  await inMenu(menu, () =>
    expect
      .element(page.getByRole('menuitemcheckbox', { name: item, exact: true }))
      .toHaveAttribute('aria-checked', String(checked)),
  )
}

test('GLA (Stochastic OT): opens with the remembered settings, runs, and writes its files', async () => {
  const { downloads } = await renderApp()
  const gla = await openGla()

  await expect
    .element(page.getByText('OTSoft 2.7 - GLA-StochasticOT - TinyIllustrativeFile.txt'))
    .toBeVisible()
  await expect
    .element(gla.getByRole('radio', { name: 'Compute ranking values for Stochastic OT' }))
    .toBeChecked()
  // The settings file VB6 ships with.
  const cycles = gla.getByLabelText('Number of times to go through forms')
  const testTrials = gla.getByLabelText('Number of times to test grammar')
  await expect.element(cycles).toHaveValue('1000000')
  await expect.element(gla.getByLabelText('Initial plasticity')).toHaveValue('.01')
  await expect.element(gla.getByLabelText('Final plasticity')).toHaveValue('.0001')
  await expect.element(testTrials).toHaveValue('100000')

  await cycles.fill('2000')
  await testTrials.fill('500')
  await run()
  await waitForDone()
  await expect.element(gla).not.toBeInTheDocument()

  await viewResults()
  const draft = viewerText()
  expect(draft).toContain(
    'Result of Applying Gradual Learning Algorithm -- Stochastic OT to TinyIllustrativeFile.txt',
  )
  expect(draft).toContain('There were a total of 2000 learning trials.')

  const files = await downloadFolder(downloads, FOLDER)
  for (const name of ['DraftOutput', 'History', 'FullHistory', 'TabbedOutput', 'Hasse'])
    expect(files.has(file(`${name}.txt`)), name).toBe(true)
  expect(files.get(file('FullHistory.txt'))).toMatch(/^Trial #\t/)
  expect(files.get(file('MostRecentRankingValues.txt'))).toMatch(/^\*NoOns\t/)
  expect(files.has(file('HistoryOfCandidateProbabilities.txt'))).toBe(false)

  // The run's values are remembered for the next time the window opens.
  await chooseMenu('Return to main menu')
  const again = await openGla()
  await expect
    .element(again.getByLabelText('Number of times to go through forms'))
    .toHaveValue('2000')
  await expect.element(again.getByLabelText('Number of times to test grammar')).toHaveValue('500')
})

test('GLA (MaxEnt): opened for Maximum Entropy, with candidate histories and no Hasse diagram', async () => {
  const { downloads } = await renderApp()
  rememberSettings()
  const gla = await openGla('Maximum Entropy')

  await expect
    .element(page.getByText('OTSoft 2.7 - GLA-MaxEnt - TinyIllustrativeFile.txt'))
    .toBeVisible()
  await expect.element(gla.getByRole('radio', { name: 'Compute weights for MaxEnt' })).toBeChecked()
  await run()
  await waitForDone()

  await viewResults()
  expect(viewerText()).toContain('Gradual Learning Algorithm -- MaxEnt')
  const files = await downloadFolder(downloads, FOLDER)
  const history = files.get(file('HistoryOfCandidateProbabilities.txt')) ?? ''
  expect(history.split('\n')[0]).toMatch(/^Trial #\t/)
  expect(history.split('\n')[1]).toMatch(/^\(initial\)/)
  expect(files.has(file('Hasse.txt'))).toBe(false)
})

test('GLA: separate initial values for Markedness and Faithfulness', async () => {
  await renderApp()
  rememberSettings()
  await openGla()
  const separateItem = 'Use separate initial values for Markedness and Faithfulness'
  const specify = 'Specify separate initial values for Markedness and Faithfulness'

  await inMenu(INITIAL_VALUES_MENU, () =>
    expect
      .element(page.getByRole('menuitemcheckbox', { name: separateItem }))
      .not.toBeInTheDocument(),
  )

  await chooseMenu(INITIAL_VALUES_MENU, specify)
  const dialog = page.getByTestId('initial-rankings-window')
  const mark = dialog.getByLabelText('Markedness constraints')
  const faith = dialog.getByLabelText('Faithfulness constraints')
  await expect.element(mark).toHaveValue('100')
  await expect.element(faith).toHaveValue('100')
  await mark.fill('abc')
  await dialog.getByRole('button', { name: 'OK' }).click()
  await answerMsgBox('You must enter a number in each box.')
  await mark.fill('50')
  await faith.fill('10')
  await dialog.getByRole('button', { name: 'OK' }).click()
  await expect.element(dialog).not.toBeInTheDocument()

  await expect
    .element(page.getByText('Separate initial rankings or weights for Markedness and Faithfulness'))
    .toBeVisible()
  await expectChecked(INITIAL_VALUES_MENU, separateItem, true)
  await expectChecked(INITIAL_VALUES_MENU, 'Use default initial values (all same)', false)

  // The dialog remembers the accepted values.
  await chooseMenu(INITIAL_VALUES_MENU, specify)
  await expect.element(mark).toHaveValue('50')
  await expect.element(faith).toHaveValue('10')
  await dialog.getByRole('button', { name: 'Cancel' }).click()

  await run()
  await waitForDone()
})

test('GLA: fully customized values, and the results of the previous run', async () => {
  await renderApp()
  rememberSettings()
  const gla = await openGla()
  const previous = 'Use results of previous run as initial values'

  await chooseMenu(INITIAL_VALUES_MENU, previous)
  await answerMsgBox(
    "Sorry, I can't find the file that stores the ranking values from the previous run.",
  )

  await chooseMenu(INITIAL_VALUES_MENU, 'Edit file for fully customized initial values')
  const template = await saveEditedFile('TinyIllustrativeFileModelParameters.txt')
  expect(template).toBe('Constraint\tInitial value\n*NoOns\t100\n*Coda\t100\nMax\t100\nDep\t100\n')
  await expect
    .element(
      gla.getByText(
        'Using customized initial ranking values from TinyIllustrativeFileModelParameters.txt',
      ),
    )
    .toBeVisible()
  await expectChecked(INITIAL_VALUES_MENU, 'Use fully customized initial values', true)
  await run()
  await waitForDone()

  // The file's existence selects it when the window opens again.
  const again = await openGla()
  await expect
    .element(again.getByText('Using customized initial ranking values from file'))
    .toBeVisible()
  await chooseMenu(INITIAL_VALUES_MENU, previous)
  await expect
    .element(again.getByText('Using result of previous run as initial ranking values'))
    .toBeVisible()
  await run()
  await waitForDone()
})

test('GLA: custom learning schedule from the edited file', async () => {
  await renderApp()
  rememberSettings()
  const gla = await openGla()

  await chooseMenu('Learning schedule', 'Edit file with custom learning schedule')
  const template = await saveEditedFile(
    'TinyIllustrativeFileCustomLearningSchedule.txt',
    'Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n300\t2\t2\t2\t2\n300\t.2\t.2\t2\t2\n',
  )
  expect(template).toContain('15000\t.2\t.2\t2\t2\n')
  await expect
    .element(gla.getByLabelText('Number of times to go through forms'))
    .toHaveValue('(cust.)')
  await expect.element(gla.getByText('Customized learning schedule in effect')).toBeVisible()
  await expectChecked('Learning schedule', 'Use custom learning schedule from file', true)

  await run()
  await waitForDone()
  await viewResults()
  expect(viewerText()).toContain('There were a total of 600 learning trials.')
})

test('GLA: a priori rankings from the A Priori Rankings menu', async () => {
  await renderApp()
  rememberSettings()
  const gla = await openGla()
  const item = 'Run GLA constrained by a priori rankings'

  await chooseMenu('A Priori Rankings', item)
  await answerMsgBox(/can't use a priori rankings until you make a file/)
  await expectChecked('A Priori Rankings', item, false)

  await chooseMenu('A Priori Rankings', 'Make or edit a file containing a priori rankings')
  await answerMsgBox(/Template for a priori rankings prepared/, 'Yes')
  await saveEditedFile(
    'TinyIllustrativeFileAPriori.txt',
    '\t*NoOns\t*Coda\tMax\tDep\n*NoOns\t\t\t\t\n*Coda\t\t\t\t\nMax\t1\t\t\t\nDep\t\t\t\t\n',
  )
  await expect.element(gla.getByText('A priori rankings in effect')).toBeVisible()
  await expectChecked('A Priori Rankings', item, true)
  // VB6 leaves the "must differ by" box hidden here.
  await expect
    .element(gla.getByLabelText('Constraints ranked a priori must differ by'))
    .not.toBeInTheDocument()

  await run()
  await waitForDone()
})

test('GLA: a run that stops leaves the window open', async () => {
  await renderApp()
  rememberSettings({ cycles: 100_000_000, testTrials: 500 })
  const gla = await openGla()

  // The progress box shows VB6 `GLAReportProgress`; Cancel.
  await run()
  const progress = gla.getByTestId('gla-progress')
  await expect.element(progress).toHaveTextContent(/Completed learning cycle # \d+ \/ 100000000 /)
  await expect.element(progress).toHaveTextContent(/Noise is currently 2\.0000\./)
  await expect
    .element(progress)
    .toHaveTextContent(/Current ranking values:\s+\d+\.\d{3}\s+\*No Onset/)
  await gla.getByRole('button', { name: 'Cancel', exact: true }).click()
  await expect.element(progress).toHaveTextContent('Learning Cancelled.')
  const runAgain = gla.getByRole('button', { name: 'Run GLA', exact: true })
  await expect.element(runAgain).toBeVisible()

  // Exact proportions with whole-number frequencies: VB6 crashes.
  await chooseMenu('Options', 'Present data to GLA in exact proportions')
  await expect
    .element(gla.getByText('Learning data presented to GLA in exact proportions'))
    .toBeVisible()
  await gla.getByLabelText('Number of times to go through forms').fill('2000')
  await runAgain.click()
  await answerMsgBox(/exact proportions is not available/)
  await expect.element(runAgain).toBeVisible()
})

test('GLA: duplicate candidates are merged on request', async () => {
  await renderApp()
  rememberSettings()
  const text = '\t\t\tC1\tC2\n\t\t\tC1\tC2\nX\tx1\t3\t1\t\n\tx2\t2\t1\t\n\tx3\t1\t\t1\n'
  await page.getByTestId('file-input').upload(new File([text], 'Dup.txt', { type: 'text/plain' }))
  await expect.element(page.getByText('OTSoft 2.7 - Dup.txt')).toBeVisible()
  await openGla()

  await run()
  await answerMsgBox(/exactly the same violations/, 'Yes')
  await waitForDone()
  await viewResults()
  expect(viewerText()).toContain('amalgamating candidates')
})

test('GLA: multiple runs write CollateRuns.txt', async () => {
  const { downloads } = await renderApp()
  rememberSettings({ cycles: 2000, testTrials: 200 })
  await openGla()
  await run()
  await waitForDone()

  const gla = await openGla()
  await chooseMenu('Options', 'Multiple runs', '10 runs')
  await expect.element(gla).not.toBeInTheDocument()

  await viewResults()
  const files = await downloadFolder(downloads, FOLDER)
  const collated = files.get(`${FOLDER}/CollateRuns.txt`) ?? ''
  expect(collated).toMatch(/^G\t10\t/m)
  expect(collated).toMatch(/^O\t/m)
})
