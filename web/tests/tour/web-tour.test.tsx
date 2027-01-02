// Screenshot tour of the web UI, mirroring conformance/automation/ui_tour.py (the VB6 tour).
// Not a test: skipped unless run with `make web-tour`. Writes tests/tour/__screenshots__/web/.
import { expect, test } from 'vitest'
import { commands, page, userEvent } from 'vitest/browser'

import {
  chooseMenu,
  clickRank,
  renderApp,
  selectFramework,
  viewResults,
  waitForDone,
} from '../helpers'

const DIR = '__screenshots__/web'
let count = 0
const shot = async (name: string) => {
  count += 1
  await page.screenshot({ path: `${DIR}/${String(count).padStart(2, '0')}-${name}.png` })
}
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const MAIN_MENUS = [
  'File',
  'Edit',
  'View',
  'Print',
  'Factorial Typology',
  'A Priori Rankings',
  'Hasse',
  'Options',
  'HTML',
  'Help',
]

async function shootMenus(prefix: string, captions: string[]) {
  for (const caption of captions) {
    await page.getByRole('menuitem', { name: caption, exact: true }).last().click()
    await shot(`${prefix}-menu-${caption.toLowerCase().replace(/[^a-z0-9]+/g, '-')}`)
    await userEvent.keyboard('{Escape}')
  }
}

/** Write a form's menu tree in ui_tour.py's format (menus-<name>.txt). */
async function dumpMenus(name: string, captions: string[]) {
  const lines: string[] = []
  const readPopup = async (popup: Element, depth: number) => {
    for (const entry of Array.from(popup.children)) {
      if (entry.getAttribute('role') === 'separator') {
        lines.push('  '.repeat(depth) + '----')
        continue
      }
      const item = entry.querySelector('[role^="menuitem"]')!
      const caption = item.querySelector('.menu-item-caption')?.textContent ?? ''
      const flags = [
        item.getAttribute('aria-checked') === 'true' && 'checked',
        item.getAttribute('aria-disabled') === 'true' && 'disabled',
      ].filter(Boolean)
      lines.push('  '.repeat(depth) + caption + (flags.length ? `  [${flags.join(', ')}]` : ''))
      if (item.getAttribute('aria-haspopup')) {
        await userEvent.hover(item)
        await sleep(200)
        const sub = entry.querySelector('[role="menu"]')
        if (sub) await readPopup(sub, depth + 1)
      }
    }
  }
  for (const caption of captions) {
    lines.push(caption)
    await page.getByRole('menuitem', { name: caption, exact: true }).last().click()
    const popups = document.querySelectorAll('[role="menu"]')
    await readPopup(popups[popups.length - 1], 1)
    await userEvent.keyboard('{Escape}')
  }
  await commands.writeFile(`tests/tour/${DIR}/menus-${name}.txt`, lines.join('\n') + '\n')
}

async function answerAny() {
  const box = page.getByTestId('msgbox')
  if (!box.query()) return
  await shot('msgbox')
  for (const name of ['OK', 'No', 'Yes', 'Cancel']) {
    const button = box.getByRole('button', { name, exact: true })
    if (button.query()) {
      await button.click()
      return
    }
  }
}

async function returnToMain() {
  await page.getByRole('menuitem', { name: 'Return to main menu' }).click()
}

async function learner(
  framework: string,
  testId: string,
  name: string,
  menus: string[],
  run: string,
) {
  await selectFramework(framework)
  await shot(`main-${name}-selected`)
  await clickRank()
  const form = page.getByTestId(testId)
  await expect.element(form).toBeVisible()
  await shot(`${name}-window`)
  await dumpMenus(name, menus)
  await shootMenus(name, menus)
  if (name === 'gla-sot') {
    await chooseMenu(
      'Initial ranking values/weights',
      'Specify separate initial values for Markedness and Faithfulness',
    )
    const dialog = page.getByTestId('initial-rankings-window')
    await expect.element(dialog).toBeVisible()
    await shot('initial-rankings')
    await dialog.getByRole('button', { name: 'Cancel', exact: true }).click()
  }
  // The VB6 tour's settings (ui_tour.py TOUR_SETTINGS).
  await form.getByRole('textbox', { name: 'Number of times to go through forms' }).fill('1000000')
  await form.getByRole('button', { name: run, exact: true }).click()
  // Shoot as soon as the progress text shows (web NHG finishes in well under a second).
  for (let i = 0; i < 200 && !form.element().textContent?.includes('Current '); i++) await sleep(5)
  await shot(`${name}-running`)
  await waitForDone()
  await answerAny()
  await shot(`main-after-${name}`)
  await viewResults()
  await shot(`${name}-viewer`)
  await returnToMain()
}

const GLA_MENUS = [
  'Initial ranking values/weights',
  'Learning schedule',
  'A Priori Rankings',
  'MaxEnt',
  'Options',
  'Help',
]
const NHG_MENUS = ['Initial rankings', 'Learning schedule', 'A Priori Rankings', 'Options', 'Help']

test.skipIf(!import.meta.env.VITE_UI_TOUR)(
  'web UI tour',
  async () => {
    await page.viewport(1100, 820)
    await renderApp()
    await shot('main-startup')
    await dumpMenus('main', MAIN_MENUS)
    await shootMenus('main', MAIN_MENUS)

    for (const label of [
      'Classical OT',
      'Maximum Entropy',
      'Noisy Harmonic Grammar',
      'Stochastic OT',
    ]) {
      await page.getByRole('button', { name: `What is it? (${label})` }).click()
      await answerAny()
    }

    await selectFramework('Classical OT')
    await shot('main-classical-selected')
    await clickRank()
    await waitForDone()
    await shot('main-after-rank')
    await viewResults()
    await shot('main-viewer')
    await returnToMain()
    await shot('main-returned')

    await chooseMenu('View', 'Show how ranking was done')
    await shot('main-how-ranked')
    await returnToMain()

    await chooseMenu('Hasse', 'View Hasse diagram')
    await sleep(1500)
    await shot('hasse')
    await chooseMenu('Close this window')

    await page
      .getByRole('button', { name: 'Factorial typology for TinyIllustrativeFile.txt' })
      .click()
    await waitForDone()
    await shot('ft-after')
    await viewResults()
    await shot('ft-viewer')
    await returnToMain()

    await chooseMenu('Print', 'Draft print (Microsoft Word not needed)')
    await shot('print')
    await page.getByRole('button', { name: 'Exit this menu' }).click()
    await chooseMenu('Help', 'About OTSoft')
    await shot('about')
    await page
      .getByTestId('about-window')
      .getByRole('button', { name: 'Close', exact: true })
      .click()

    await learner('Stochastic OT', 'gla-window', 'gla-sot', GLA_MENUS, 'Run')
    await learner('Maximum Entropy', 'gla-window', 'gla-maxent', GLA_MENUS, 'Run')

    await clickRank()
    await chooseMenu('MaxEnt', 'Run the batch version of MaxEnt')
    const batch = page.getByTestId('batch-maxent-window')
    await expect.element(batch).toBeVisible()
    await shot('batch-maxent-window')
    await dumpMenus('batch-maxent', ['Options', 'Help'])
    await batch.getByRole('button', { name: 'Run maxent', exact: true }).click()
    await sleep(1500)
    await shot('batch-maxent-running')
    await waitForDone()
    await shot('main-after-batch-maxent')
    await viewResults()
    await shot('batch-maxent-viewer')
    await returnToMain()

    await learner('Noisy Harmonic Grammar', 'nhg-window', 'nhg', NHG_MENUS, 'Run Noisy HG')

    // Last: a priori rankings stay in effect for the later runs.
    await chooseMenu('A Priori Rankings', 'Make or edit a file containing a priori rankings')
    await sleep(500)
    await shot('msgbox')
    await page.getByTestId('msgbox').getByRole('button', { name: 'No', exact: true }).click()
    await shot('main-apriori-on')
  },
  1_800_000,
)
