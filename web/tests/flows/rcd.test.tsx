import { expect, test } from 'vitest'
import { page } from 'vitest/browser'

import { clickDownload, loadExample, loadFile, normalizeOutput, renderApp } from '../helpers'

/** Build a valid a priori rankings file for a given set of constraint abbreviations with no rankings set. */
function emptyAprioriFile(abbrevs: string[]): string {
  const header = '\t' + abbrevs.join('\t')
  const rows = abbrevs.map((a) => a + '\t'.repeat(abbrevs.length))
  return [header, ...rows].join('\n')
}

test('RCD: load example, run, see results, download', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Classical OT', { exact: true }).click()
  await page.getByText('Run RCD Algorithm').click()

  // Assert results appear
  await expect
    .element(page.getByText('A ranking was found that generates the correct outputs'))
    .toBeVisible()
  await expect.element(page.getByText('Stratum 1')).toBeVisible()

  // Download menu appears and works
  await clickDownload('Download Results')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileOutput.txt')
  expect(normalizeOutput(downloads[0].content)).toMatchInlineSnapshot(`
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



    The final rankings obtained are as follows:

          *Coda >> Max
          *NoOns >> Dep


    5. Mini-Tableaux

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
})

test('RCD: download HTML tableaux', async () => {
  const { downloads } = renderApp()
  await loadExample()

  // Switch to "Never switch" axis mode so HTML uses the normal (non-transposed) layout
  await page.getByRole('radio', { name: 'Never switch' }).click()

  await page.getByText('Classical OT', { exact: true }).click()
  await page.getByText('Run RCD Algorithm').click()
  await expect
    .element(page.getByText('A ranking was found that generates the correct outputs'))
    .toBeVisible()

  await clickDownload('Download HTML')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileOutput.html')
  const html = normalizeOutput(downloads[0].content)
  // Verify it's a complete HTML document with styled tableaux
  expect(html).toContain('<!DOCTYPE html>')
  expect(html).toContain('<title>OTSoft 2.7 TinyIllustrativeFile.txt</title>')
  expect(html).toContain('<TIMESTAMP>')
  expect(html).toContain('1. Result')
  expect(html).toContain('A ranking was found that generates the correct outputs.')
  expect(html).toContain('2. Tableaux')
  expect(html).toContain('/a/')
  expect(html).toContain('/tat/')
  expect(html).toContain('/at/')
  // Shading classes present
  expect(html).toContain('class="cl4"')
  expect(html).toContain('class="cl8"')
  // Fatal violation markers
  expect(html).toContain('*!')
  // Winner marker
  expect(html).toContain('&#x261E;')
  expect(html).toContain('3. Status of Proposed Constraints')
  expect(html).toContain('4. Ranking Arguments')
  expect(html).toContain('5. Mini-Tableaux')
})

test('RCD: download sorted input file', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Classical OT', { exact: true }).click()
  await page.getByText('Run RCD Algorithm').click()
  await expect
    .element(page.getByText('A ranking was found that generates the correct outputs'))
    .toBeVisible()

  await clickDownload('Download Sorted Input')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileSorted.txt')
  // VB6 quirk: with mini-tableaux on (the default), each mini-tableau rewrites Sorted.txt,
  // so the file holds the last one (winner frequency blanked). Matches the VB6 golden.
  expect(downloads[0].content).toMatchInlineSnapshot(`
    "			*No Onset	Max(t)	Dep(?)
    			*NoOns	Max	Dep
    at	?a			 1 	 1 
    	a		 1 	 1 	
    "
  `)
})

test('RCD: download log file', async () => {
  const { downloads } = renderApp()
  await loadExample()

  await page.getByText('Classical OT', { exact: true }).click()
  await page.getByText('Run RCD Algorithm').click()
  await expect
    .element(page.getByText('A ranking was found that generates the correct outputs'))
    .toBeVisible()

  await clickDownload('Download Log')

  await expect.poll(() => downloads).toHaveLength(1)
  expect(downloads[0].filename).toBe('TinyIllustrativeFileHowIRanked.txt')
  expect(downloads[0].content).toContain('Application of Constraint Demotion')
  expect(downloads[0].content).toContain('Ranking is complete and yields successful grammar.')
})

test('RCD: a priori rankings file upload', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Classical OT', { exact: true }).click()

  // Enable a priori rankings checkbox
  await page.getByRole('checkbox', { name: 'Use a priori rankings' }).first().click()

  // Upload an empty apriori file (no rankings enforced — same result as no file)
  const abbrevs = ['*NoOns', '*Coda', 'Max', 'Dep']
  const content = emptyAprioriFile(abbrevs)
  const file = new File([content], 'APrioriRankings.txt', { type: 'text/plain' })
  await page.getByTestId('rcd-apriori-file-input').upload(file)

  // Filename appears in button label
  await expect.element(page.getByText('Loaded: APrioriRankings.txt')).toBeVisible()

  // RCD runs successfully with the apriori file
  await page.getByText('Run RCD Algorithm').click()
  await expect
    .element(page.getByText('A ranking was found that generates the correct outputs'))
    .toBeVisible()
})

test('RCD: a priori warning names the real files', async () => {
  renderApp()
  await loadExample()

  await page.getByText('Classical OT', { exact: true }).click()
  await page.getByRole('checkbox', { name: 'Use a priori rankings' }).first().click()
  const content =
    '\tWrong\t*Coda\tMax\tDep\n*NoOns\t\t\t\t\n*Coda\t\t\t\t\nMax\t\t\t\t\nDep\t\t\t\t\n'
  const file = new File([content], 'APrioriRankings.txt', { type: 'text/plain' })
  await page.getByTestId('rcd-apriori-file-input').upload(file)

  await page.getByText('Run RCD Algorithm').click()
  await expect.element(page.getByText(/TinyIllustrativeFileAPriori\.txt/)).toBeVisible()
  await expect.element(page.getByText(/input file TinyIllustrativeFile\.txt/)).toBeVisible()
})

test('RCD: a Windows-1252 input file downloads Windows-1252 bytes', async () => {
  const { downloads } = renderApp()
  await loadFile('tests/fixtures/Windows1252Cafe.txt')

  // Only unswitched tableaux contain `¦`.
  await page.getByText('Never switch', { exact: true }).click()
  await page.getByText('Classical OT', { exact: true }).click()
  await page.getByText('Run RCD Algorithm').click()
  await expect.element(page.getByText('Stratum 1')).toBeVisible()
  await clickDownload('Download Results')

  await expect.poll(() => downloads).toHaveLength(1)
  const { bytes } = downloads[0]
  // `é` is the single byte 0xE9 and the tableau's `¦` the single byte 0xA6; there is no BOM.
  expect(Array.from(bytes)).toContain(0xe9)
  expect(Array.from(bytes)).toContain(0xa6)
  expect(Array.from(bytes)).not.toContain(0xc3)
  expect(bytes.slice(0, 3)).not.toEqual(new Uint8Array([0xef, 0xbb, 0xbf]))
  expect(downloads[0].content).toContain('café')
})
