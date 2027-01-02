import { beforeEach, expect, test } from 'vitest'
import { page } from 'vitest/browser'
import { render } from 'vitest-browser-react'

import { DownloadProvider } from '../../src/contexts/downloadContext'
import { resetGlaSession } from '../../src/forms/gla/settings'
import { mainDefaults } from '../../src/forms/main/settings'
import { BatchMaxEntWindow } from '../../src/forms/maxent/BatchMaxEntWindow'
import {
  type OutputFiles,
  OutputFilesProvider,
  useOutputFiles,
} from '../../src/session/outputFiles'
import { TINY_ILLUSTRATIVE_FILE } from '../../src/session/recentFiles'
import { MsgBoxProvider } from '../../src/ui/msgBox'
import { initWasm } from '../../src/wasm'
import { answerMsgBox, normalizeOutput } from '../helpers'

beforeEach(() => {
  resetGlaSession()
})

/**
 * Render the batch MaxEnt window on its own (the main window opens it from the GLA window's
 * MaxEnt menu), exposing the output folder and whether the run finished.
 */
async function renderBatchMaxEnt() {
  await initWasm()
  const state = { finished: false, outputs: null as OutputFiles | null }
  function Probe() {
    state.outputs = useOutputFiles()
    return null
  }
  render(
    <DownloadProvider value={() => {}}>
      <MsgBoxProvider>
        <OutputFilesProvider folder="FilesForTinyIllustrativeFile">
          <Probe />
          <BatchMaxEntWindow
            input={TINY_ILLUSTRATIVE_FILE}
            main={mainDefaults()}
            onFinished={() => {
              state.finished = true
            }}
            onClose={() => {}}
            onConstrainByAprioriChange={() => {}}
          />
        </OutputFilesProvider>
      </MsgBoxProvider>
    </DownloadProvider>,
  )
  const window = page.getByTestId('batch-maxent-window')
  await expect
    .element(window.getByText('OTSoft 2.7 - MaxEnt - TinyIllustrativeFile.txt'))
    .toBeVisible()
  return { window, state, file: (name: string) => state.outputs?.get(name)?.text ?? '' }
}

test('batch MaxEnt: run and write the draft output and history files', async () => {
  const { window, state, file } = await renderBatchMaxEnt()

  // The iterations box shows the remembered "times to go through forms".
  const iterations = window.getByRole('textbox', {
    name: 'Number of iteration: more is more accurate',
  })
  await expect.element(iterations).toHaveValue('1000000')
  await iterations.fill('5')

  await window.getByRole('button', { name: 'Run maxent' }).click()
  await expect.poll(() => state.finished).toBe(true)

  expect(normalizeOutput(file('TinyIllustrativeFileDraftOutput.txt'))).toMatchInlineSnapshot(`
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

    Learning time:  <TIME> minutes


    "
  `)

  const weights = file('TinyIllustrativeFileHistoryOfWeights.txt').split('\n').filter(Boolean)
  // Header, the initial weights (row 0), then one row per iteration.
  expect(weights).toHaveLength(7)
  expect(weights[1]).toMatch(/^0\t/)
  expect(weights[6]).toMatch(/^5\t/)
  expect(file('TinyIllustrativeFileHistoryOfOutputProbabilities.txt')).not.toBe('')
})

test('batch MaxEnt: a blank weight limit stops the run', async () => {
  const { window, state } = await renderBatchMaxEnt()
  await window.getByRole('textbox', { name: 'Minimum' }).fill('')
  await window.getByRole('button', { name: 'Run maxent' }).click()
  await answerMsgBox('Please specify a minimum weight.  A typically-used value is zero.')
  expect(state.finished).toBe(false)
})

test('batch MaxEnt: the progress box shows the last report until Cancel', async () => {
  const { window, state } = await renderBatchMaxEnt()
  await window
    .getByRole('textbox', { name: 'Number of iteration: more is more accurate' })
    .fill('100000000')
  await window.getByRole('button', { name: 'Run maxent' }).click()
  const progress = window.getByTestId('maxent-progress')
  // VB6 `MaxEntReportProgress`, every 10000 iterations.
  await expect.element(progress).toHaveTextContent(/Completed learning cycle # \d+0000 /)
  await expect.element(progress).toHaveTextContent('Log probability of data:')
  await expect.element(progress).toHaveTextContent(/Current weights:\s+\d/)
  await window.getByRole('button', { name: 'Cancel', exact: true }).click()
  await expect.element(progress).toHaveTextContent('Learning Cancelled.')
  expect(state.finished).toBe(false)
})
