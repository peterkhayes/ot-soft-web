import { expect, test } from 'vitest'
import { page } from 'vitest/browser'

import { clickDownload, loadExample, renderApp } from '../helpers'

test('NHG: load example, run, see results, download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  // Switch to Noisy Harmonic Grammar framework — radio input is display:none, click label text
  await page.getByText('Noisy Harmonic Grammar', { exact: true }).click()

  // Run NHG
  await page.getByText('Run Noisy HG').click()

  // Assert structural results appear (no content snapshot — stochastic output)
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()
  await expect.element(page.getByText('Log likelihood of data:')).toBeVisible()
  await expect
    .element(page.getByRole('heading', { name: 'Matchup to Input Frequencies' }))
    .toBeVisible()

  // Download menu appears
  await clickDownload('Download Results')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileNHGOutput.txt')
  expect(downloads[0].content).toBeTruthy()
})

test('NHG: custom learning schedule runs successfully', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Noisy Harmonic Grammar', { exact: true }).click()

  // Enable custom schedule by clicking the label text
  await page.getByText('Use custom learning schedule').click()

  // The textarea should appear with a default schedule
  await expect.element(page.getByRole('textbox')).toBeVisible()

  // Run with the default template schedule
  await page.getByText('Run Noisy HG').click()

  // Results should still appear
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()
  await expect.element(page.getByText('Log likelihood of data:')).toBeVisible()
})

test('NHG: load custom schedule from file', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Noisy Harmonic Grammar', { exact: true }).click()
  await page.getByText('Use custom learning schedule').click()

  // Upload a schedule file
  const content =
    'Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n' +
    '5000\t2\t2\t2\t2\n' +
    '5000\t0.2\t0.2\t2\t2'
  const file = new File([content], 'MySchedule.txt', { type: 'text/plain' })
  await page.getByTestId('nhg-schedule-file-input').upload(file)

  // Button label updates to show the filename
  await expect.element(page.getByText('Loaded: MySchedule.txt')).toBeVisible()

  // Run succeeds with the uploaded schedule
  await page.getByText('Run Noisy HG').click()
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()
})

test('NHG: generate full history and download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Noisy Harmonic Grammar', { exact: true }).click()

  // Enable full history generation
  await page.getByText('Generate full history (with input/output annotations)').click()

  await page.getByText('Run Noisy HG').click()

  // Wait for results
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await clickDownload('Download Full History')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileFullHistory.txt')

  // Content should have Trial header and data rows
  const lines = downloads[0].content.split('\n').filter((l: string) => l.length > 0)
  expect(lines[0]).toMatch(/^Trial\t/)
  expect(lines[1]).toMatch(/^\(Initial\)/)
  expect(lines.length).toBeGreaterThan(2)
})

test('NHG: generate history and download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Noisy Harmonic Grammar', { exact: true }).click()

  // Enable history generation
  await page.getByText('Generate history of weights').click()

  await page.getByText('Run Noisy HG').click()

  // Wait for results
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await clickDownload('Download History')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileHistory.txt')

  // Content should be tab-separated without Trial column (NHG format)
  const lines = downloads[0].content.split('\n').filter((l: string) => l.length > 0)
  expect(lines.length).toBeGreaterThan(1)
  // Header should not start with "Trial"
  expect(lines[0]).not.toMatch(/^Trial/)
  // Header should contain constraint abbreviations separated by tabs
  expect(lines[0]).toContain('\t')
})

test('NHG: tabbed output and most recent weights download', async () => {
  const { downloads } = renderApp()
  await loadExample()
  await page.getByText('Noisy Harmonic Grammar', { exact: true }).click()
  await page.getByText('Run Noisy HG').click()
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await clickDownload('Download Most Recent Weights')
  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileMostRecentWeights.txt')
  // VB6 layout: abbreviation, tab, Print # number (sign slot and trailing space)
  const weightLines = downloads[0].content.split('\n').filter((l: string) => l.length > 0)
  expect(weightLines).toHaveLength(4)
  expect(weightLines[0]).toMatch(/^\*NoOns\t -?[\d.]+ $/)

  await clickDownload('Download Tabbed Output')
  await expect.poll(() => downloads).toHaveLength(2)
  expect(downloads[1].filename).toBe('TinyIllustrativeFileTabbedOutput.txt')
  expect(downloads[1].content).toContain('\t\t\t*NoOns\t')
})

test('NHG: separate initial weights and weights from the previous run', async () => {
  renderApp()
  await loadExample()
  await page.getByText('Noisy Harmonic Grammar', { exact: true }).click()

  // Previous-run option is unavailable until a run has finished.
  await expect
    .element(page.getByRole('radio', { name: 'Weights from the previous run' }))
    .toBeDisabled()

  await page.getByText('Separate initial weights for markedness and faithfulness').click()
  await page.getByText('Run Noisy HG').click()
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await expect
    .element(page.getByRole('radio', { name: 'Weights from the previous run' }))
    .toBeEnabled()
  await page.getByText('Weights from the previous run').click()
  await page.getByText('Run Noisy HG').click()
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()
})

test('NHG: a priori rankings stop learning, as in the original', async () => {
  renderApp()
  await loadExample()
  await page.getByText('Noisy Harmonic Grammar', { exact: true }).click()

  await page.getByRole('checkbox', { name: 'Use a priori rankings' }).click()
  const content =
    '\t*NoOns\t*Coda\tMax\tDep\n*NoOns\t\t1\t\t\n*Coda\t\t\t\t\nMax\t\t\t\t\nDep\t\t\t\t\n'
  const file = new File([content], 'APriori.txt', { type: 'text/plain' })
  await page.getByTestId('nhg-apriori-file-input').upload(file)
  await expect.element(page.getByText('Constraints ranked a priori must differ by')).toBeVisible()

  await page.getByText('Run Noisy HG').click()
  await expect.element(page.getByText('Error running NHG:')).toBeVisible()
})
