import { expect, test } from 'vitest'
import { page } from 'vitest/browser'

import { clickDownload, loadExample, normalizeOutput, renderApp } from '../helpers'

test('MaxEnt: load example, run, see results, download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  // Maximum Entropy is the default framework; run directly
  await page.getByText('Run MaxEnt').click()

  // Assert results appear
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()
  await expect.element(page.getByText('Log probability of data:')).toBeVisible()
  await expect.element(page.getByRole('heading', { name: 'Predicted Probabilities' })).toBeVisible()

  // Download menu appears and works
  await clickDownload('Download Results')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileMaxEntOutput.txt')
  expect(normalizeOutput(downloads[0].content)).toMatchInlineSnapshot(`
    "Result of Applying Maximum Entropy to TinyIllustrativeFile.txt


    OTSoft 2.7, release date 2/1/2026

    <TIMESTAMP>


    For more detailed examination of results, please use a spreadsheet program to open the file 
    TabbedOutput.txt, located in the folder FilesForTinyIllustrativeFile.


    1. Constraints and weights


      20.725	*No Onset
      20.725	*Coda
       0.000	Max(t)
       0.000	Dep(?)


    2. Inputs, candidates, input frequencies, input proportions, predicted probabilities

    Inputs  Candidates  Input frequencies  Input proportions  Predicted probabilities
    a                           0                  0.000               0.000         
                ?a              1                  1.000               1.000         
                a               0                  0.000               0.000         


    Inputs  Candidates  Input frequencies  Input proportions  Predicted probabilities
    tat                         0                  0.000               0.000         
                ta              1                  1.000               1.000         
               tat              0                  0.000               0.000         


    Inputs  Candidates  Input frequencies  Input proportions  Predicted probabilities
    at                          0                  0.000               0.000         
                ?a              1                  1.000               1.000         
               ?at              0                  0.000               0.000         
                a               0                  0.000               0.000         
                at              0                  0.000               0.000         


    Probability of data =  0


    3. Weights Found

    20.725    20.725   *No Onset
    20.725    20.725   *Coda
    0.000     0.000   Max(t)
    0.000     0.000   Dep(?)

    4. Tableaux

    Input  Candidate  Harmony  exp(-H)  Predicted  Observed  *NoOns  *Coda    Max    Dep 
                                                             20.725  20.725  0.000  0.000
              ?a       0.000    1.000     1.000     1.000                             *  
               a      20.725    0.000     0.000     0.000      *                         

    Input  Candidate  Harmony  exp(-H)  Predicted  Observed  *NoOns  *Coda    Max    Dep 
                                                             20.725  20.725  0.000  0.000
              ta       0.000    1.000     1.000     1.000                      *         
              tat     20.725    0.000     0.000     0.000              *                 

    Input  Candidate  Harmony  exp(-H)  Predicted  Observed  *NoOns  *Coda    Max    Dep 
                                                             20.725  20.725  0.000  0.000
              ?a       0.000    1.000     1.000     1.000                      *      *  
              ?at     20.725    0.000     0.000     0.000              *              *  
               a      20.725    0.000     0.000     0.000      *               *         
              at      41.451    0.000     0.000     0.000      *       *                 

    Learning time:  0.000 minutes


    "
  `)
})

test('MaxEnt: generate history of weights and download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  // History generation is on by default (as in VB6 Form_Load)

  // Run MaxEnt
  await page.getByText('Run MaxEnt').click()

  // Wait for results
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await clickDownload('Download History')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileHistoryOfWeights.txt')

  // MaxEnt history is deterministic — snapshot the content
  const content = downloads[0].content
  // Header should start with tab (leading tab) and contain constraint names
  const lines = content.split('\n').filter((l: string) => l.length > 0)
  expect(lines[0]).toMatch(/^\t/)
  // Should have header + initial (row 0) + 5 iterations = 7 lines
  expect(lines.length).toBe(7)
  // First data row should be iteration 0 with all zeros
  expect(lines[1]).toMatch(/^0\t/)
  // Last data row should be iteration 5
  expect(lines[6]).toMatch(/^5\t/)
})

test('MaxEnt: generate history of output probabilities and download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  // Output probability history is on by default (as in VB6 Form_Load)

  // Run MaxEnt
  await page.getByText('Run MaxEnt').click()

  // Wait for results
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await clickDownload('Download Output Probability History')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileHistoryOfOutputProbabilities.txt')

  // MaxEnt output prob history is deterministic — check structure
  const content = downloads[0].content
  const lines = content.split('\n').filter((l: string) => l.length > 0)

  // Header should contain input form names
  expect(lines[0]).toContain('a')
  expect(lines[0]).toContain('tat')
  expect(lines[0]).toContain('at')

  // Should have header + 5 iteration rows = 6 lines
  expect(lines.length).toBe(6)

  // First data row should be iteration 1 (no initial row)
  expect(lines[1]).toMatch(/^1\t/)

  // Last data row should be iteration 5
  expect(lines[5]).toMatch(/^5\t/)
})

test('MaxEnt: decimal places input controls the report formatting', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByLabelText('Decimal places').fill('1')
  await page.getByText('Run MaxEnt').click()
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  await clickDownload('Download Results')
  await expect.poll(() => downloads).toHaveLength(1)
  const weightLines = downloads[0].content
    .split('\n')
    .filter((line: string) => line.includes('*Coda') && /^\s*\d/.test(line))
  // Section 1 lists weights with one decimal instead of the default three.
  expect(weightLines[0]).toMatch(/^\s*20\.7\t\*Coda$/)
})
