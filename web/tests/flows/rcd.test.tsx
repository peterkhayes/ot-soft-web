import { expect, test } from 'vitest'
import { page, userEvent } from 'vitest/browser'

import {
  answerMsgBox,
  chooseMenu,
  downloadFolder,
  downloadShownFile,
  loadFile,
  normalizeOutput,
  rankClassical,
  renderApp,
  viewerText,
  viewResults,
} from '../helpers'

const DRAFT = 'TinyIllustrativeFileDraftOutput.txt'
const FOLDER = 'FilesForTinyIllustrativeFile'

test('Classical OT: rank, view results, download the draft output', async () => {
  const { downloads } = await renderApp()
  await rankClassical()

  // View Results is emphasized after a run, and shows the draft output in the main window.
  await expect
    .element(page.getByRole('button', { name: 'View Results' }))
    .toHaveClass(/command-button--default/)
  await viewResults()
  expect(viewerText()).toContain('A ranking was found that generates the correct outputs.')

  const draft = await downloadShownFile(downloads, DRAFT)
  expect(draft.filename).toBe(DRAFT)
  expect(normalizeOutput(draft.content)).toMatchInlineSnapshot(`
    "Results of Applying Recursive Constraint Demotion to TinyIllustrativeFile.txt


    <TIMESTAMP>

    OTSoft 2.7, release date 2/1/2026


    1. Result

    A ranking was found that generates the correct outputs.

       Stratum #1
          *No Onset                                 *NoOns
          *Coda                                     *Coda
       Stratum #2
          Max(t)                                    Max
          Dep(?)                                    Dep

    2. Tableaux


    /a/: 
           |>?a| a
    *NoOns |   |1!
    *Coda  |   |  
    -------|---|--
    Max    |   |  
    Dep    |1  |  

    /tat/: 
           |>ta| tat
    *NoOns |   |    
    *Coda  |   | 1! 
    -------|---|----
    Max    |1  |    
    Dep    |   |    

    /at/: 
           |>?a| ?at| a| at
    *NoOns |   |    |1!|1! 
    *Coda  |   | 1! |  |1  
    -------|---|----|--|---
    Max    |1  |    |1 |   
    Dep    |1  | 1  |  |   

    3. Status of Proposed Constraints:  Necessary or Unnecessary

       *NoOns  Necessary
       *Coda   Necessary
       Max     Not necessary (but included to show Faithfulness violations
                  of a winning candidate)
       Dep     Not necessary (but included to show Faithfulness violations
                  of a winning candidate)

    A check has determined that the grammar will still work even if the 
    constraints marked above as unnecessary are removed en masse.


    4. Ranking Arguments, based on the Fusional Reduction Algorithm

    This run sought to obtain the Skeletal Basis, intended to keep each final ranking argument as pithy as possible.

    Original set of ERCs

    Index  ERC   Reason                         
    1      WeeL  for /a/, ?a >> a, ?a >> a      
    2      eWLe  for /tat/, ta >> tat, ?a >> ?at
    3      WWLL  for /at/, ?a >> at             

    Recursive ranking search

    Recursive search has now reached this location in the search tree:  1


       Fusion of this ERC set is:  WWLL

       The following ERCs form the total information-loss residue:

          WeeL
          eWLe

       Fusion of total residue:  WWLL


       Skeletal basis of the fusion:  WWee

       WWee has no L's, so it cannot be retained in the Skeletal Basis.

    Recursive search has now reached this location in the search tree:  1, 1

    Current set of ERCs is based on constraint #1, *NoOns

    Working with the following ERC set:

          eWLe

       Fusion of this ERC set is:  eWLe

       The following ERCs form the total information-loss residue:



       eWLe has a null residue 
    and thus may be retained in the Skeletal Basis of ERCs.

    Recursive search has now reached this location in the search tree:  1, 2

    Current set of ERCs is based on constraint #2, *Coda

    Working with the following ERC set:

          WeeL

       Fusion of this ERC set is:  WeeL

       The following ERCs form the total information-loss residue:



       WeeL has a null residue 
    and thus may be retained in the Skeletal Basis of ERCs.



    5. Ranking argumentation:  Final result

    The following set of ERCs forms the Skeletal Basis for the ERC set as a whole, 
    and thus encapsulates the available ranking information.

          eWLe
          WeeL

    The final rankings obtained are as follows:

          *Coda >> Max
          *NoOns >> Dep


    6. Mini-Tableaux

    The following small tableaux may be useful in presenting ranking arguments. 
    They include all winner-rival comparisons in which there is just one 
    winner-preferring constraint and at least one loser-preferring constraint.  
    Constraints not violated by either candidate are omitted.


    /a/: 
           |>?a| a
    *NoOns |   |1 
    -------|---|--
    Dep    |1  |  

    /tat/: 
          |>ta| tat
    *Coda |   | 1  
    ------|---|----
    Max   |1  |    

    /at/: 
          |>?a| ?at
    *Coda |   | 1  
    ------|---|----
    Max   |1  |    
    Dep   |1  | 1  

    /at/: 
           |>?a| a
    *NoOns |   |1 
    -------|---|--
    Max    |1  |1 
    Dep    |1  |  
    "
  `)

  // Return to main menu brings the controls back.
  await chooseMenu('Return to main menu')
  await expect.element(page.getByTestId('results-viewer')).not.toBeInTheDocument()
  await expect.element(page.getByRole('radio', { name: 'Classical OT' })).toBeVisible()
})

test('Classical OT: View ▸ Show how ranking was done', async () => {
  const { downloads } = await renderApp()
  await rankClassical()
  await chooseMenu('View', 'Show how ranking was done')
  expect(viewerText()).toContain('Application of Constraint Demotion')
  const log = await downloadShownFile(downloads, 'HowIRankedTinyIllustrativeFile.txt')
  expect(log.content).toContain('Ranking is complete and yields successful grammar.')
})

test('Classical OT: the FilesFor folder holds the VB6 output files', async () => {
  const { downloads } = await renderApp()
  await page.getByRole('radio', { name: 'Never switch axes' }).click()
  await chooseMenu('Options', 'On ranking, save copy of input file, sorted by rank')
  await rankClassical()
  await viewResults()

  const files = await downloadFolder(downloads, FOLDER)
  expect([...files.keys()].sort()).toEqual([
    `${FOLDER}/HowIRankedTinyIllustrativeFile.txt`,
    `${FOLDER}/ResultsForTinyIllustrativeFile.htm`,
    `${FOLDER}/StringencyRelationsAmongContraintsForTinyIllustrativeFile.txt`,
    `${FOLDER}/TinyIllustrativeFileDraftOutput.txt`,
    `${FOLDER}/TinyIllustrativeFileHasse.txt`,
    `${FOLDER}/TinyIllustrativeFileSorted.txt`,
  ])

  const html = normalizeOutput(files.get(`${FOLDER}/ResultsForTinyIllustrativeFile.htm`)!)
  expect(html).toContain('<!DOCTYPE html>')
  expect(html).toContain('<title>OTSoft 2.7 TinyIllustrativeFile.txt</title>')
  expect(html).toContain('A ranking was found that generates the correct outputs.')
  expect(html).toContain('class="cl4"')
  expect(html).toContain('&#x261E;')
  expect(html).toContain('. Mini-Tableaux')

  // VB6 quirk: with mini-tableaux on (the default), each mini-tableau rewrites Sorted.txt,
  // so the file holds the last one (winner frequency blanked). Matches the VB6 golden.
  expect(files.get(`${FOLDER}/TinyIllustrativeFileSorted.txt`)).toMatchInlineSnapshot(`
    "			*No Onset	Max(t)	Dep(?)
    			*NoOns	Max	Dep
    at	?a			 1 	 1 
    	a		 1 	 1 	
    "
  `)
})

test('Classical OT: A Priori Rankings menu makes, uses and requires the a priori file', async () => {
  const { downloads } = await renderApp()

  // Without the file, the menu's toggle refuses.
  await chooseMenu('A Priori Rankings', 'Rank constraints constrained by a priori rankings')
  await answerMsgBox(/a priori/i)

  // Make a template, decline to edit it: the toggle is now checked.
  await chooseMenu('A Priori Rankings', 'Make or edit a file containing a priori rankings')
  await answerMsgBox(/TinyIllustrativeFileAPriori\.txt/, 'No')
  await chooseMenu('A Priori Rankings')
  await expect
    .element(
      page.getByRole('menuitemcheckbox', {
        name: 'Rank constraints constrained by a priori rankings',
      }),
    )
    .toHaveAttribute('aria-checked', 'true')
  await userEvent.keyboard('{Escape}')

  // An empty template constrains nothing: the ranking still succeeds.
  await rankClassical()
  await viewResults()
  expect(viewerText()).toContain('A ranking was found that generates the correct outputs.')
  const files = await downloadFolder(downloads, FOLDER)
  expect(files.get(`${FOLDER}/TinyIllustrativeFileAPriori.txt`)).toMatchInlineSnapshot(`
    "	*NoOns	*Coda	Max	Dep
    *NoOns				
    *Coda				
    Max				
    Dep				
    "
  `)
})

test('Classical OT: a Windows-1252 input file downloads Windows-1252 bytes', async () => {
  const { downloads } = await renderApp()
  await loadFile('tests/fixtures/Windows1252Cafe.txt')

  // Only unswitched tableaux contain `¦`.
  await page.getByRole('radio', { name: 'Never switch axes' }).click()
  await rankClassical()
  await viewResults()
  const { bytes, content } = await downloadShownFile(downloads, 'Windows1252CafeDraftOutput.txt')

  // `é` is the single byte 0xE9 and the tableau's `¦` the single byte 0xA6; there is no BOM.
  expect(Array.from(bytes)).toContain(0xe9)
  expect(Array.from(bytes)).toContain(0xa6)
  expect(Array.from(bytes)).not.toContain(0xc3)
  expect(bytes.slice(0, 3)).not.toEqual(new Uint8Array([0xef, 0xbb, 0xbf]))
  expect(content).toContain('café')
})

test('View Results before any run says there is no output yet', async () => {
  await renderApp()
  await page.getByRole('button', { name: 'View Results' }).click()
  await answerMsgBox(/I can't display an output/)
  await expect.element(page.getByTestId('results-viewer')).not.toBeInTheDocument()
})
