import { expect, test } from 'vitest'
import { page, userEvent } from 'vitest/browser'

import {
  answerMsgBox,
  chooseMenu,
  downloadFolder,
  downloadShownFile,
  normalizeOutput,
  renderApp,
  viewerText,
  viewResults,
  waitForDone,
} from '../helpers'

const FOLDER = 'FilesForTinyIllustrativeFile'
const FT_BUTTON = 'Factorial typology for TinyIllustrativeFile.txt'

async function runFactorialTypology() {
  await page.getByRole('button', { name: FT_BUTTON }).click()
  await waitForDone()
}

test('Factorial typology: run, view results, download the draft output and t-order', async () => {
  const { downloads } = await renderApp()
  await runFactorialTypology()

  await viewResults()
  expect(viewerText()).toContain('List of Winners')
  const draft = await downloadShownFile(downloads, 'TinyIllustrativeFileDraftOutput.txt')
  expect(normalizeOutput(draft.content)).toMatchInlineSnapshot(`
    "Results of Factorial Typology Search

    <TIMESTAMP>

    OTSoft 2.7, release date 2/1/2026

    Source file:  TinyIllustrativeFile.txt


    1. Constraints

        Full Name  Abbr. 
    1.  *No Onset  *NoOns
    2.  *Coda      *Coda 
    3.  Max(t)     Max   
    4.  Dep(?)     Dep   

    All rankings were considered.




    2. Summary Information

    With 4 constraints, the number of logically possible grammars is 24.

    There were 4 different output patterns.

    Forms marked as winners in the input file are marked with >.

           Output #1   Output #2   Output #3   Output #4
    /a/   >?a         >?a          a           a 
    /tat/ >ta          tat        >ta          tat 
    /at/  >?a          ?at         a           at 


    3. List of Winners

    The following specifies for each candidate whether there is at least one ranking that derives it:

    /a/:  
       [?a]:           yes
       [a]:            yes
    /tat/:  
       [ta]:           yes
       [tat]:          yes
    /at/:  
       [?a]:           yes
       [?at]:          yes
       [a]:            yes
       [at]:           yes

    4. T-orders

    The t-order is the set of implications in a factorical typology.

    If this input  has this output  then this input  has this output
    /at/           [?a]             /a/              [?a]           
    /at/           [?a]             /tat/            [ta]           
    /at/           [?at]            /a/              [?a]           
    /at/           [?at]            /tat/            [tat]          
    /at/           [a]              /a/              [a]            
    /at/           [a]              /tat/            [ta]           
    /at/           [at]             /a/              [a]            
    /at/           [at]             /tat/            [tat]          

    Nothing is implicated by these input-output pairs:

    Input  Candidate
    a      ?a       
    a      a        
    tat    ta       
    tat    tat      

    For a tabbed listing of the t-order found here, see the file 
    FilesForTinyIllustrativeFile\\TinyIllustrativeFile.

    "
  `)

  const files = await downloadFolder(downloads, FOLDER)
  // VB6 empties ResultsFor<name>.htm for a factorial typology, so it is not in the folder.
  expect([...files.keys()].sort()).toEqual([
    `${FOLDER}/TinyIllustrativeFileDraftOutput.txt`,
    `${FOLDER}/TinyIllustrativeFileTOrder.txt`,
  ])
  expect(files.get(`${FOLDER}/TinyIllustrativeFileTOrder.txt`)).toMatchInlineSnapshot(`
    "If this input	yields this output	then this input	yields this output
    at	?a	a	?a
    at	?a	tat	ta
    at	?at	a	?a
    at	?at	tat	tat
    at	a	a	a
    at	a	tat	ta
    at	at	a	a
    at	at	tat	tat

    Nothing is implicated by these input-output pairs:
    Input	Candidate
    a	?a
    a	a
    tat	ta
    tat	tat
    "
  `)

  // View as web page finds no HTML file, as in VB6.
  await chooseMenu('Return to main menu')
  await chooseMenu('View', 'View result as web page')
  await answerMsgBox(/ResultsForTinyIllustrativeFile\.htm/)
})

test('Factorial typology: the two summary files, viewed from the menu', async () => {
  const { downloads } = await renderApp()
  await chooseMenu('Factorial Typology', 'Generate compact factorial typology summary file')
  await chooseMenu('Factorial Typology', 'Compact file collapsing neutralized outputs')
  await runFactorialTypology()

  await chooseMenu('Factorial Typology', 'View compact factorial typology summary file')
  const ftSum = await downloadShownFile(downloads, 'TinyIllustrativeFileFTSum.txt')
  expect(ftSum.content).toMatchInlineSnapshot(`
    "/a/	/tat/	/at/
    ?a	ta	?a
    ?a	tat	?at
    a	ta	a
    a	tat	at
    "
  `)

  await chooseMenu('Factorial Typology', 'View compact file collapsing neutralized outputs')
  const compact = await downloadShownFile(downloads, 'TinyIllustrativeFileCompactSum.txt')
  expect(compact.content).toMatchInlineSnapshot(`
    "2	?a	ta	
    3	?a	tat	?at	
    2	a	ta	
    3	a	tat	at	
    "
  `)
})

test('Factorial typology: tableaux and ranking arguments in the complete listing', async () => {
  await renderApp()
  // Checking tableaux also checks rankings (VB6).
  await chooseMenu('Factorial Typology', 'Include tableaux in results')
  await chooseMenu('Factorial Typology')
  await expect
    .element(page.getByRole('menuitemcheckbox', { name: 'Include rankings in results' }))
    .toHaveAttribute('aria-checked', 'true')
  await userEvent.keyboard('{Escape}')
  await runFactorialTypology()

  await viewResults()
  const content = viewerText()
  expect(content).toContain('Complete Listing of Output Patterns')
  expect(content.match(/Tableaux:/g)).toHaveLength(4)
  expect(
    content.match(/Ranking Arguments, based on the Fusional Reduction Algorithm/g),
  ).toHaveLength(4)
})
