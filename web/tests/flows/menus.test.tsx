// Each window's menus match VB6's (vb6-menus/: the VB6 UI tour's menu dumps, from the shipped
// OTSoft 2.7), except:
// - DROPPED items, which have no meaning in a browser (web/CLAUDE.md);
// - items the port has not implemented yet, shown greyed out with a note (`notYetAvailable`);
// - Open recent, which lists this browser's recent files.
// After a new VB6 tour: copy its menus-*.txt here (CRLF → LF).
import { expect, test } from 'vitest'
import { page } from 'vitest/browser'

import {
  chooseMenu,
  clickRank,
  rankClassical,
  renderApp,
  selectFramework,
  viewResults,
} from '../helpers'
import { NOT_YET_AVAILABLE_FLAG, readMenus } from '../menus'
import vb6BatchMaxEnt from './vb6-menus/batch-maxent.txt?raw'
import vb6GlaMaxEnt from './vb6-menus/gla-maxent.txt?raw'
import vb6GlaSot from './vb6-menus/gla-sot.txt?raw'
import vb6Main from './vb6-menus/main.txt?raw'
import vb6MainViewer from './vb6-menus/main-viewer.txt?raw'
import vb6Nhg from './vb6-menus/nhg.txt?raw'

const WORD = 'Needs Microsoft Word'
const EXIT = 'Close the browser tab instead'

/** VB6 menu items left out of the web UI (captions without `&`), with the reason. */
const DROPPED_FROM_MAIN: Record<string, string> = {
  'Save As': 'VB6 itself only says it is deactivated',
  Exit: EXIT,
  'Prepare for printing (MS Word)': WORD,
  'Prepare for quality printing (Microsoft Word)': WORD,
  'Print constraint names in small caps': 'Only adds formatting codes for the Word macro',
  'Delete temporary files on exit': 'The web version makes no temporary files',
  'Edit OTSoftAuxiliarySoftwareLocations.txt': 'The web version uses no auxiliary programs',
}
const DROPPED_FROM_LEARNERS: Record<string, string> = { 'View manual as Word file': WORD }

const OPEN_RECENT = 'Open recent'

interface Form {
  name: string
  vb6: string
  dropped: Record<string, string>
  /** Open the window; returns the element holding its menu bar. */
  open: () => Promise<Element>
}

const mainWindow = () => document.querySelector('[role="menubar"]')!.parentElement!

async function openLearner(framework: string, testId: string): Promise<Element> {
  await selectFramework(framework)
  await clickRank()
  const form = page.getByTestId(testId)
  await expect.element(form).toBeVisible()
  return form.element()
}

const FORMS: Form[] = [
  { name: 'main', vb6: vb6Main, dropped: DROPPED_FROM_MAIN, open: async () => mainWindow() },
  {
    name: 'main (results viewer)',
    vb6: vb6MainViewer,
    dropped: {
      ...DROPPED_FROM_MAIN,
      'Reload TinyIllustrativeFile.txt': 'A web page cannot reread a file from disk',
    },
    open: async () => {
      await rankClassical()
      await viewResults()
      return mainWindow()
    },
  },
  {
    name: 'GLA (Stochastic OT)',
    vb6: vb6GlaSot,
    dropped: DROPPED_FROM_LEARNERS,
    open: () => openLearner('Stochastic OT', 'gla-window'),
  },
  {
    name: 'GLA (MaxEnt)',
    vb6: vb6GlaMaxEnt,
    dropped: DROPPED_FROM_LEARNERS,
    open: () => openLearner('Maximum Entropy', 'gla-window'),
  },
  {
    name: 'NHG',
    vb6: vb6Nhg,
    dropped: { ...DROPPED_FROM_LEARNERS, Exit: EXIT },
    open: () => openLearner('Noisy Harmonic Grammar', 'nhg-window'),
  },
  {
    name: 'batch MaxEnt',
    vb6: vb6BatchMaxEnt,
    dropped: {},
    open: async () => {
      await openLearner('Maximum Entropy', 'gla-window')
      await chooseMenu('MaxEnt', 'Run the batch version of MaxEnt')
      const form = page.getByTestId('batch-maxent-window')
      await expect.element(form).toBeVisible()
      return form.element()
    },
  },
]

interface Line {
  depth: number
  caption: string
  flags: string[]
}

/** Parse a menu dump; captions lose `&`s, VB6 shortcut texts and trailing spaces. */
function parse(dump: string): Line[] {
  return dump
    .split('\n')
    .filter((line) => line.trim())
    .map((line) => {
      const [, indent, rest] = /^( *)(.*)$/.exec(line)!
      const [, caption, flags] = /^(.*?)(?: {2}\[(.*)\])?$/.exec(rest)!
      return {
        depth: indent.length / 2,
        caption: caption.replace(/\t.*$/, '').replace(/&/g, '').trimEnd(),
        flags: flags ? flags.split(', ') : [],
      }
    })
}

/** Remove each line matching `drop`, with its submenu. */
function without(lines: Line[], drop: (line: Line) => boolean): Line[] {
  const kept: Line[] = []
  let droppedDepth: number | null = null
  for (const line of lines) {
    if (droppedDepth !== null && line.depth > droppedDepth) continue
    droppedDepth = drop(line) ? line.depth : null
    if (droppedDepth === null) kept.push(line)
  }
  return kept
}

const format = (lines: Line[]) =>
  lines
    .map(
      (l) => '  '.repeat(l.depth) + l.caption + (l.flags.length ? `  [${l.flags.join(', ')}]` : ''),
    )
    .join('\n')

/** Open recent's entries and state depend on the history, not the form: keep just its caption. */
function withoutRecentFiles(lines: Line[]): Line[] {
  const index = lines.findIndex((l) => l.caption === OPEN_RECENT)
  if (index < 0) return lines
  const { depth } = lines[index]
  const end = lines.findIndex((l, i) => i > index && l.depth <= depth)
  return [
    ...lines.slice(0, index),
    { depth, caption: OPEN_RECENT, flags: [] },
    ...(end < 0 ? [] : lines.slice(end)),
  ]
}

test.each(FORMS)('$name menus match VB6', async ({ vb6, dropped, open }) => {
  await renderApp()
  const web = parse(await readMenus(await open()))
  const vb6Lines = parse(vb6)

  for (const caption of Object.keys(dropped)) {
    expect(
      vb6Lines.some((l) => l.caption === caption),
      `dropped item not in VB6: ${caption}`,
    ).toBe(true)
  }
  const expected = without(vb6Lines, (l) => l.caption in dropped)
  // Not yet implemented: greyed out on purpose.
  const actual = web.map((l) =>
    l.flags.includes(NOT_YET_AVAILABLE_FLAG) ? { ...l, flags: [] } : l,
  )
  expect(format(withoutRecentFiles(actual))).toBe(format(withoutRecentFiles(expected)))
})
