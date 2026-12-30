import { expect, test, vi } from 'vitest'
import { page } from 'vitest/browser'

import { clickDownload, loadExample, renderApp } from '../helpers'

test('GLA (Stochastic OT): load example, run, see results, download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  // Switch to Stochastic OT framework — radio input is display:none, click label text
  await page.getByText('Stochastic OT', { exact: true }).click()

  // Run GLA
  await page.getByText('Run GLA').click()

  // Assert structural results appear (no content snapshot — stochastic output)
  await expect
    .element(page.getByRole('heading', { name: 'Constraint Ranking Values' }))
    .toBeVisible()
  await expect.element(page.getByText('Log likelihood of data:')).toBeVisible()
  await expect
    .element(page.getByRole('heading', { name: 'Matchup to Input Frequencies' }))
    .toBeVisible()

  // Download menu appears
  await clickDownload('Download Results')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileGLA-StochasticOTOutput.txt')
  expect(downloads[0].content).toBeTruthy()
})

test('GLA (Stochastic OT): Hasse diagram appears after run', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByText('Run GLA').click()

  // Hasse diagram section appears
  await expect.element(page.getByText('Hasse Diagram')).toBeVisible()

  // Download menu is available in the Hasse section
  const hasse = page.getByTestId('hasse-diagram')
  await expect.element(hasse.getByRole('button', { name: 'Download' })).toBeVisible()
})

test('GLA (Stochastic OT): pairwise ranking probabilities table appears', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByText('Run GLA').click()

  // Pairwise ranking probabilities section appears
  await expect
    .element(page.getByRole('heading', { name: 'Pairwise Ranking Probabilities' }))
    .toBeVisible()
})

test('GLA (Online MaxEnt): Hasse diagram not shown', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByRole('radio', { name: 'Online MaxEnt (weights)' }).click()
  await page.getByText('Run GLA').click()

  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()
  // Hasse diagram should NOT appear in MaxEnt mode
  await expect.element(page.getByText('Hasse Diagram')).not.toBeInTheDocument()
  // Pairwise ranking probabilities should NOT appear in MaxEnt mode
  await expect.element(page.getByText('Pairwise Ranking Probabilities')).not.toBeInTheDocument()
})

test('GLA (Online MaxEnt): switch mode, run, see results', async () => {
  renderApp() // downloads not needed for this test
  await loadExample()

  // Switch to Stochastic OT framework
  await page.getByText('Stochastic OT', { exact: true }).click()

  // Switch to Online MaxEnt mode inside GLA panel
  await page.getByRole('radio', { name: 'Online MaxEnt (weights)' }).click()

  await page.getByText('Run GLA').click()

  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()
  await expect.element(page.getByText('Log likelihood of data:')).toBeVisible()
})

test('GLA (Online MaxEnt): tabbed output download', async () => {
  const { downloads } = renderApp()
  await loadExample()
  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByRole('radio', { name: 'Online MaxEnt (weights)' }).click()
  await page.getByText('Run GLA').click()
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await clickDownload('Download Tabbed Output')
  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileTabbedOutput.txt')
  expect(downloads[0].content).toContain('Input#\tInput\tCand#\tCand\t')
})

test('GLA: merging duplicate candidates changes the matchup and the report', async () => {
  const { downloads } = renderApp()
  await expect.element(page.getByTestId('file-input')).toBeInTheDocument()
  const text = '\t\t\tC1\tC2\n\t\t\tC1\tC2\nX\tx1\t3\t1\t\n\tx2\t2\t1\t\n\tx3\t1\t\t1\n'
  await page.getByTestId('file-input').upload(new File([text], 'Dup.txt', { type: 'text/plain' }))
  await expect.element(page.getByText('Tableau Analysis')).toBeVisible()
  await page.getByText('Stochastic OT', { exact: true }).click()
  await page
    .getByLabelText('Candidates with identical violations')
    .first()
    .selectOptions('Merge into a single virtual candidate')
  await page.getByText('Run GLA').click()

  await expect.element(page.getByRole('cell', { name: 'x1 & x2' })).toBeVisible()
  await clickDownload('Download Results')
  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].content).toContain('1. Candidates with duplicate violations')
  expect(downloads[0].content).toContain('amalgamating candidates')
})

test('GLA: custom learning schedule runs successfully', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()

  // Enable custom schedule by clicking the label text
  await page.getByText('Use custom learning schedule').click()

  // The schedule textarea should appear with a default schedule template
  await expect.element(page.getByText('Trials\tPlastMark', { exact: false })).toBeVisible()

  // Run with the default template schedule
  await page.getByText('Run GLA').click()

  // Results should still appear
  await expect
    .element(page.getByRole('heading', { name: 'Constraint Ranking Values' }))
    .toBeVisible()
  await expect.element(page.getByText('Log likelihood of data:')).toBeVisible()
})

test('GLA: multiple runs downloads CollateRuns.txt', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()

  // 10 full-length runs are too slow for CI; this test checks the download flow, not convergence.
  await page.getByLabelText('Cycles').fill('50000')

  // Click "Run 10 times & Download" (default is 10 runs)
  await page.getByText('Run 10 times & Download').click()

  // Wait for all runs to complete and trigger the download
  await vi.waitFor(() => expect(downloads).toHaveLength(1), { timeout: 170_000 })
  expect(downloads[0].filename).toContain('CollateRuns')

  // Content should have G and O records
  const content = downloads[0].content
  expect(content).toMatch(/^G\t/m)
  expect(content).toMatch(/^O\t/m)
})

test('GLA: exact proportions with whole frequencies is reported as an error (VB6 crashes)', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByText('Present data in exact proportions').click()
  await page.getByText('Run GLA').click()

  await expect.element(page.getByText('Error running GLA:')).toBeVisible()
  await expect.element(page.getByText(/not available/)).toBeVisible()
})

test('GLA: load custom schedule from file', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByText('Use custom learning schedule').click()

  // Upload a schedule file
  const content =
    'Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n' +
    '15000\t2\t2\t2\t2\n' +
    '15000\t0.2\t0.2\t2\t2'
  const file = new File([content], 'MySchedule.txt', { type: 'text/plain' })
  await page.getByTestId('gla-schedule-file-input').upload(file)

  // Button label updates to show the filename
  await expect.element(page.getByText('Loaded: MySchedule.txt')).toBeVisible()

  // Run succeeds with the uploaded schedule
  await page.getByText('Run GLA').click()
  await expect
    .element(page.getByRole('heading', { name: 'Constraint Ranking Values' }))
    .toBeVisible()
})

test('GLA: generate full history and download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()

  // Enable full history generation
  await page.getByText('Generate full history (with input/output annotations)').click()

  await page.getByText('Run GLA').click()

  // Wait for results
  await expect
    .element(page.getByRole('heading', { name: 'Constraint Ranking Values' }))
    .toBeVisible()

  await clickDownload('Download Full History')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileFullHistory.txt')

  // Content should have Trial # header and data rows
  const lines = downloads[0].content.split('\n').filter((l: string) => l.length > 0)
  expect(lines[0]).toMatch(/^Trial #\t/)
  expect(lines[1]).toMatch(/^\(Initial\)/)
  expect(lines.length).toBeGreaterThan(2)
})

test('GLA: a priori rankings section appears in both Stochastic OT and MaxEnt', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await expect.element(page.getByText('A priori rankings', { exact: true })).toBeVisible()

  await page.getByRole('radio', { name: 'Online MaxEnt (weights)' }).click()
  await expect.element(page.getByText('A priori rankings', { exact: true })).toBeVisible()
})

test('GLA: load a priori file and run', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()

  // Enable a priori rankings checkbox
  await page.getByRole('checkbox', { name: 'Use a priori rankings' }).click()

  // Upload a minimal a priori file (*NoOns >> *Coda from TinyIllustrativeFile)
  // Full 4-constraint table: *NoOns, *Coda, Max, Dep
  const aprioriContent =
    '\t*NoOns\t*Coda\tMax\tDep\n*NoOns\t\t1\t\t\n*Coda\t\t\t\t\nMax\t\t\t\t\nDep\t\t\t\t\n'
  const file = new File([aprioriContent], 'APriori.txt', { type: 'text/plain' })
  await page.getByTestId('gla-apriori-file-input').upload(file)

  // Gap input should now be visible
  await expect.element(page.getByText('Constraints ranked a priori must differ by')).toBeVisible()

  // Run GLA — should succeed
  await page.getByText('Run GLA').click()
  await expect
    .element(page.getByRole('heading', { name: 'Constraint Ranking Values' }))
    .toBeVisible()
})

test('GLA: generate history and download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()

  // Enable history generation
  await page.getByText('Generate history of ranking values').click()

  await page.getByText('Run GLA').click()

  // Wait for results
  await expect
    .element(page.getByRole('heading', { name: 'Constraint Ranking Values' }))
    .toBeVisible()

  await clickDownload('Download History')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileHistory.txt')

  // Content should be tab-separated with Trial header
  const lines = downloads[0].content.split('\n').filter((l: string) => l.length > 0)
  expect(lines[0]).toMatch(/^Trial\t/)
  expect(lines.length).toBeGreaterThan(1)
})

test('GLA (Online MaxEnt): candidate probability history download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByRole('radio', { name: 'Online MaxEnt (weights)' }).click()

  // Enable candidate probability history
  await page.getByText('Generate history of candidate probabilities').click()

  await page.getByText('Run GLA').click()

  // Wait for results
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await clickDownload('Download Candidate Probability History')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileHistoryOfCandidateProbabilities.txt')

  // Content structure
  const lines = downloads[0].content.split('\n').filter((l: string) => l.length > 0)
  expect(lines[0]).toMatch(/^Trial #\t/)
  expect(lines[1]).toMatch(/^\(initial\)/)
  expect(lines.length).toBeGreaterThan(2)
})

test('GLA (Stochastic OT): fully customized initial values from the generated template', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByText('Use fully customized initial values').click()
  await page
    .getByTestId('gla-initial-rankings')
    .getByRole('button', { name: 'Reset to default' })
    .click()
  await page.getByText('Run GLA').click()

  await expect
    .element(page.getByRole('heading', { name: 'Constraint Ranking Values' }))
    .toBeVisible()
})

test('GLA (MaxEnt): Gaussian prior with blank Sigma column reports the VB6 crash', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Stochastic OT', { exact: true }).click()
  await page.getByRole('radio', { name: 'Online MaxEnt (weights)' }).click()
  await page.getByText(/Gaussian prior/).click()
  await page
    .getByTestId('gla-initial-rankings')
    .getByRole('button', { name: 'Reset to default' })
    .click()
  await page.getByText('Run GLA').click()

  await expect.element(page.getByText(/sigma = 0/)).toBeVisible()
})

test('GLA: previous-run initial values do not carry over to another tableau', async () => {
  renderApp()
  await loadExample()
  await page.getByText('Stochastic OT', { exact: true }).click()

  const previousRun = page.getByRole('radio', { name: /Use results of previous run/ })
  await expect.element(previousRun).toBeDisabled()

  await page.getByText('Run GLA').click()
  await expect
    .element(page.getByRole('heading', { name: 'Constraint Ranking Values' }))
    .toBeVisible()
  await expect.element(previousRun).toBeEnabled()

  // A different tableau (one constraint) has no previous run of its own.
  const other = new File(['\t\t\tC1\n\t\t\tC1\nin\tout\t1\t0\n\tother\t0\t1\n'], 'Other.txt', {
    type: 'text/plain',
  })
  await page.getByTestId('file-input').upload(other)
  await expect
    .element(page.getByRole('radio', { name: /Use results of previous run/ }))
    .toBeDisabled()
})
