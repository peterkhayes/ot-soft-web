// Screenshot tour of the web UI, mirroring conformance/automation/ui_tour.py (the VB6 tour):
// same steps, same shot names, so `make ui-compare` can pair them. Not a test: skipped unless
// run with `make web-tour`. Writes tests/tour/__screenshots__/web/: NN-<name>.png and tour.json.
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
/** Words of a MsgBox's text in its shot name (ui_tour.py MSGBOX_NAME_WORDS). */
const MSGBOX_NAME_WORDS = 6
/** Characters of a MsgBox's text in its caption (ui_tour.py MSGBOX_CAPTION_LENGTH). */
const MSGBOX_CAPTION_LENGTH = 100

interface Shot {
  step: string
  name: string
  file: string
  caption?: string
}
const shots: Shot[] = []
let currentStep = ''

/** As ui_tour.py `slug`: lowercase, `&`s dropped, other non-alphanumerics → `-`. */
const slug = (text: string) =>
  text
    .replace(/&/g, '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-|-$/g, '')

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function shot(name: string, caption?: string) {
  const taken = shots.filter((s) => s.name === name || s.name.startsWith(`${name}~`)).length
  const unique = taken ? `${name}~${taken + 1}` : name
  const file = `${String(shots.length + 1).padStart(2, '0')}-${unique}.png`
  shots.push({ step: currentStep, name: unique, file, caption })
  await page.screenshot({ path: `${DIR}/${file}` })
}

/** Screenshot each dropdown of the menu bar in `container`. */
async function shootMenus(prefix: string, container: Element) {
  const bar = container.querySelector('[role="menubar"]')!
  for (const top of Array.from(bar.querySelectorAll('[role="menuitem"][aria-haspopup]'))) {
    await userEvent.click(top)
    await shot(`${prefix}-menu-${slug(top.textContent ?? '')}`)
    await userEvent.keyboard('{Escape}')
  }
}

const mainWindow = () => document.querySelector('[role="menubar"]')!.parentElement!

/** Screenshot the open MsgBox (named from its text, as in ui_tour.py) and answer it. */
async function answerAny(prefer = ['OK', 'No', 'Yes', 'Cancel']) {
  const box = page.getByTestId('msgbox')
  if (!box.query()) return
  const text = (box.element().querySelector('.msgbox-text')?.textContent ?? '')
    .replace(/\s+/g, ' ')
    .trim()
  await shot(
    `msgbox-${slug(text).split('-').slice(0, MSGBOX_NAME_WORDS).join('-')}`,
    `MsgBox: ${text.slice(0, MSGBOX_CAPTION_LENGTH)}`,
  )
  for (const name of prefer) {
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

/** Run a step (ui_tour.py `step`); its title groups the shots in `make ui-compare`. */
async function step(title: string, fn: () => Promise<void>) {
  currentStep = title
  await fn()
  await answerAny()
}

async function learner(framework: string, testId: string, name: string, run: string) {
  await selectFramework(framework)
  await shot(`main-${name}-selected`)
  await clickRank()
  const form = page.getByTestId(testId)
  await expect.element(form).toBeVisible()
  await shot(`${name}-window`)
  await shootMenus(name, form.element())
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
  await runLearner(form, name, run)
}

/** Run, shoot mid-run, wait for the window to close, shoot the result (ui_tour.py `run_learner`). */
async function runLearner(form: ReturnType<typeof page.getByTestId>, name: string, run: string) {
  await form.getByRole('button', { name: run, exact: true }).click()
  // Shoot as soon as the progress text shows (web NHG finishes in well under a second).
  for (let i = 0; i < 200 && !/Current /.test(form.element().textContent ?? ''); i++) await sleep(5)
  await shot(`${name}-running`)
  await waitForDone()
  await answerAny()
  await shot(`main-after-${name}`)
  await viewResults()
  await shot(`${name}-viewer`)
  await returnToMain()
}

test.skipIf(!import.meta.env.VITE_UI_TOUR)(
  'web UI tour',
  async () => {
    await page.viewport(1100, 820)
    await renderApp()

    await step('Main window', async () => {
      await shot('main-startup')
      await shootMenus('main', mainWindow())
    })

    await step('What is it? buttons', async () => {
      for (const label of [
        'Classical OT',
        'Maximum Entropy',
        'Noisy Harmonic Grammar',
        'Stochastic OT',
      ]) {
        await page.getByRole('button', { name: `What is it? (${label})` }).click()
        await answerAny()
      }
    })

    await step('Classical OT', async () => {
      await selectFramework('Classical OT')
      await shot('main-classical-selected')
      await clickRank()
      await waitForDone()
      await shot('main-after-rank')
      await viewResults()
      await shot('main-viewer')
      await shootMenus('main-viewer', mainWindow())
      await returnToMain()
      await shot('main-returned')
    })

    await step('Show how ranking was done', async () => {
      await chooseMenu('View', 'Show how ranking was done')
      await shot('main-how-ranked')
      await returnToMain()
    })

    await step('Hasse diagram', async () => {
      await chooseMenu('Hasse', 'View Hasse diagram')
      await sleep(1500)
      await shot('hasse')
      await chooseMenu('Close this window')
    })

    await step('Factorial typology', async () => {
      await page
        .getByRole('button', { name: 'Factorial typology for TinyIllustrativeFile.txt' })
        .click()
      await waitForDone()
      await shot('ft-after')
      await viewResults()
      await shot('ft-viewer')
      await returnToMain()
    })

    await step('Print and About', async () => {
      await chooseMenu('Print', 'Draft print (Microsoft Word not needed)')
      await shot('print')
      await page.getByRole('button', { name: 'Exit this menu' }).click()
      await chooseMenu('Help', 'About OTSoft')
      await shot('about')
      await page
        .getByTestId('about-window')
        .getByRole('button', { name: 'Close', exact: true })
        .click()
    })

    await step('Stochastic OT (GLA)', () =>
      learner('Stochastic OT', 'gla-window', 'gla-sot', 'Run'),
    )
    await step('Online MaxEnt (GLA)', () =>
      learner('Maximum Entropy', 'gla-window', 'gla-maxent', 'Run'),
    )

    await step('Batch MaxEnt', async () => {
      await clickRank()
      await chooseMenu('MaxEnt', 'Run the batch version of MaxEnt')
      const batch = page.getByTestId('batch-maxent-window')
      await expect.element(batch).toBeVisible()
      await shot('batch-maxent-window')
      await shootMenus('batch-maxent', batch.element())
      await runLearner(batch, 'batch-maxent', 'Run maxent')
    })

    await step('Noisy Harmonic Grammar', () =>
      learner('Noisy Harmonic Grammar', 'nhg-window', 'nhg', 'Run Noisy HG'),
    )

    // Last here (VB6: after Factorial typology): a priori rankings stay in effect for later runs.
    await step('A priori rankings', async () => {
      await chooseMenu('A Priori Rankings', 'Make or edit a file containing a priori rankings')
      await sleep(500)
      await answerAny(['No'])
      await shot('main-apriori-on')
    })

    await commands.writeFile(`tests/tour/${DIR}/tour.json`, JSON.stringify(shots, null, 2) + '\n')
  },
  1_800_000,
)
