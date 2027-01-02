import { expect, test } from 'vitest'
import { page } from 'vitest/browser'

import { answerMsgBox, chooseMenu, rankClassical, renderApp } from '../helpers'

const HASSE_WINDOW = 'hasse-window'

async function openHasseWindow() {
  await chooseMenu('Hasse', 'View Hasse diagram')
  const window = page.getByTestId(HASSE_WINDOW)
  await expect
    .poll(() => window.getByTestId('hasse-diagram').element().querySelector('svg'))
    .toBeTruthy()
  return window
}

test('Hasse: the diagram of the last ranking, with SVG and PNG downloads', async () => {
  const { blobDownloads } = await renderApp()
  await rankClassical()
  const window = await openHasseWindow()

  await window.getByRole('button', { name: 'Download TinyIllustrativeFileHasse.svg' }).click()
  await expect.poll(() => blobDownloads).toHaveLength(1)
  expect(blobDownloads[0].blob.type).toBe('image/svg+xml')
  const svg = await blobDownloads[0].blob.text()
  expect(svg).toContain('*NoOns')
  expect(svg).toContain('*Coda')

  await window.getByRole('button', { name: 'Download TinyIllustrativeFileHasse.png' }).click()
  await expect.poll(() => blobDownloads).toHaveLength(2)
  expect(blobDownloads[1].filename).toBe('TinyIllustrativeFileHasse.png')
  expect(blobDownloads[1].blob.type).toBe('image/png')

  await chooseMenu('Close this window')
  await expect.element(page.getByTestId(HASSE_WINDOW)).not.toBeInTheDocument()
})

test('Hasse: no diagram without ranking arguments', async () => {
  await renderApp()
  await page.getByRole('checkbox', { name: 'Include ranking arguments' }).click()
  await rankClassical()
  await chooseMenu('Hasse', 'View Hasse diagram')
  await answerMsgBox(/can't show you a Hasse diagram/)
  await expect.element(page.getByTestId(HASSE_WINDOW)).not.toBeInTheDocument()
})

test('Hasse: editing the source asks for a replot first', async () => {
  await renderApp()
  await rankClassical()
  await chooseMenu('Hasse', 'Edit the source file underlying Hasse diagram')
  const editor = page.getByTestId('file-editor')
  await editor.getByRole('button', { name: 'Save', exact: true }).click()

  await chooseMenu('Hasse', 'View Hasse diagram')
  await answerMsgBox(/Replot Hasse Diagram/)
  await chooseMenu('Hasse', 'Replot Hasse diagram from altered source file')
  await openHasseWindow()
})
