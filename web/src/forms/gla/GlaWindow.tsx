/**
 * VB6 `GLA` form (`boersma.frm`): the Gradual Learning Algorithm, for Stochastic OT and online
 * MaxEnt. The main window's Rank button opens it in either framework.
 *
 * Web counterparts of Windows-only behavior:
 * - Files VB6 opens in Excel/Notepad (model parameters, learning schedule, a priori rankings)
 *   open in a `FileEditorWindow`; VB6's "I can't find Excel" question is left out.
 * - Help ▸ "View manual as Adobe PDF file" opens OTSoft's web page; "View manual as Word file"
 *   is left out.
 * - Multiple runs write `CollateRuns.txt` into the output folder, but not the per-run folders
 *   (`FilesFor<i><name>`) VB6 also fills.
 */
import './gla.css'

import { useState } from 'react'

import { useLocalStorage } from '../../hooks/useLocalStorage.ts'
import { outputFileNames } from '../../session/inputFile.ts'
import { useOutputFiles } from '../../session/outputFiles.tsx'
import { CommandButton, Frame, OptionButton, TextBox } from '../../ui/controls.tsx'
import { type Menu, SEPARATOR } from '../../ui/MenuBar.tsx'
import { useMsgBox } from '../../ui/msgBox.tsx'
import { Window } from '../../ui/Window.tsx'
import { InitialRankings, type JobArgs, type JobName, type JobResult } from '../../wasm.ts'
import { glaDefaults } from '../../wasmDefaults.ts'
import { makeOrEditAprioriFile } from '../aprioriFile.ts'
import { AboutWindow } from '../dialogs/AboutWindow.tsx'
import {
  DEFAULT_INITIAL_RANKING,
  InitialRankingsWindow,
} from '../dialogs/InitialRankingsWindow.tsx'
import { FileEditorWindow, type FileEditorWindowProps } from '../FileEditorWindow.tsx'
import { type JobProgress, useLearnerJob } from '../learnerJob.ts'
import type { GlaMode, GlaWindowProps } from '../learnerWindows.ts'
import { MANUAL_URL, NO_APRIORI_FILE } from '../main/messages.ts'
import { askDuplicateHandling, showWarnings } from '../main/runs.ts'
import { OVERFLOW_MESSAGE, toSingle, vbLong, vbStr, vbVal } from '../vbNumbers.ts'
import * as msg from './messages.ts'
import {
  glaOptions,
  modelParametersTemplate,
  multipleRunsProgressText,
  readRunFiles,
  type RunChoices,
  type RunContext,
  runOutputFiles,
} from './run.ts'
import {
  GLA_SETTINGS_STORAGE_KEY,
  glaSession,
  type GlaSettings,
  glaSettingsDefaults,
  updateGlaSession,
} from './settings.ts'

const VERSION = '2.7'

const FRAMEWORK_CAPTION: Record<GlaMode, string> = {
  stochastic: 'GLA-StochasticOT',
  maxent: 'GLA-MaxEnt',
}

/** Options ▸ Multiple runs. */
const RUN_COUNTS = [10, 100, 1000] as const

/** What "Use custom learning schedule" puts in the schedule's text boxes. */
const CUSTOM_BOX_TEXT = '(cust.)'
const CUSTOM_SCHEDULE_BOXES = {
  cycles: CUSTOM_BOX_TEXT,
  upper: CUSTOM_BOX_TEXT,
  lower: CUSTOM_BOX_TEXT,
}

// ─── Initial ranking values/weights ─────────────────────────────────────────

/** The menu's mutually exclusive items. */
type InitialItem = 'allSame' | 'markFaith' | 'fullyCustomized' | 'previousRun'

const INITIAL_CHOICE: Record<InitialItem, InitialRankings> = {
  allSame: InitialRankings.AllSame,
  markFaith: InitialRankings.MarkednessFaithfulness,
  fullyCustomized: InitialRankings.FullyCustomized,
  previousRun: InitialRankings.ValuesFromPreviousRun,
}

interface InitialValues {
  /** The checked item. */
  checked: InitialItem
  /** VB6 `InitialRankingChoice`: follows `checked`, except after a Gaussian-prior run. */
  choice: InitialRankings
  /** `lblCustomRank`'s caption, or null while it is hidden. */
  label: string | null
  /** "Use separate initial values…" (hidden until the dialog's OK). */
  separateVisible: boolean
  /** "Use fully customized initial values" (hidden until there is a file). */
  fullyCustomizedVisible: boolean
}

/** `GLA.Main`: fully customized values if the model parameters file exists, else all the same. */
function initialValuesOnOpen(hasModelParameters: boolean): InitialValues {
  return hasModelParameters
    ? {
        checked: 'fullyCustomized',
        choice: InitialRankings.FullyCustomized,
        label: msg.CUSTOM_RANK_LABELS.fullyCustomized,
        separateVisible: false,
        fullyCustomizedVisible: true,
      }
    : {
        checked: 'allSame',
        choice: InitialRankings.AllSame,
        label: null,
        separateVisible: false,
        fullyCustomizedVisible: false,
      }
}

// ─── Other state ────────────────────────────────────────────────────────────

/** The four text boxes `GLA.Main` fills from the remembered settings. */
interface Boxes {
  cycles: string
  upper: string
  lower: string
  test: string
}

/** VB6 `Trim(Str(global))` for each box. */
function boxesFrom(s: GlaSettings): Boxes {
  return {
    cycles: vbStr(s.cycles),
    upper: vbStr(s.initialPlasticity, 'single'),
    lower: vbStr(s.finalPlasticity, 'single'),
    test: vbStr(s.testTrials),
  }
}

/** Checkable menu items that start from their `.frm` state each time the window opens. */
interface MenuChecks {
  gaussianPrior: boolean
  negativeWeights: boolean
  pairwise: boolean
  history: boolean
  fullHistory: boolean
  candidateProbHistory: boolean
}

const MENU_CHECKS_ON_OPEN: MenuChecks = {
  gaussianPrior: false,
  // `gNegativeWeightsOK`, which VB6 never manages to read back from its settings file.
  negativeWeights: false,
  pairwise: false,
  history: true,
  fullHistory: true,
  candidateProbHistory: true,
}

/** "Run GLA constrained by a priori rankings" and the controls it shows. */
interface Apriori {
  checked: boolean
  /** "A priori rankings in effect". */
  labelVisible: boolean
  /** "Constraints ranked a priori must differ by" and its text box. */
  gapVisible: boolean
}

/** How the progress box reports the job in flight. */
type ProgressReport = { kind: 'learning' } | { kind: 'multipleRuns' }

/** The box's text for the job in flight; empty until the engine's first report. */
function reportText(report: ProgressReport, { completed, total, text }: JobProgress): string {
  switch (report.kind) {
    case 'learning':
      // VB6 `GLAReportProgress`, then `GLATestGrammar`'s test progress (formatted in Rust).
      return text
    case 'multipleRuns':
      return multipleRunsProgressText(completed, total)
    default: {
      const unreachable: never = report
      return unreachable
    }
  }
}

type Dialog =
  | { kind: 'editor'; props: Omit<FileEditorWindowProps, 'onClose'> }
  | { kind: 'initialRankings' }
  | { kind: 'about' }

/** `ObtainInformationFromMainWindow` and friends: a box's `Val`, assigned to a `Long`. */
function longFromBox(text: string): number {
  const value = vbLong(vbVal(text))
  if (value === null) throw new Error(OVERFLOW_MESSAGE)
  return value
}

export function GlaWindow({
  input,
  main,
  mode,
  onFinished,
  onClose,
  onOpenBatchMaxEnt,
  onConstrainByAprioriChange,
}: GlaWindowProps) {
  const outputs = useOutputFiles()
  const msgBox = useMsgBox()
  const names = outputFileNames(input.name)

  const [settings, setSettings] = useLocalStorage<GlaSettings>(
    GLA_SETTINGS_STORAGE_KEY,
    glaSettingsDefaults(),
  )
  const [framework, setFramework] = useState<GlaMode>(mode)
  const [boxes, setBoxes] = useState<Boxes>(() => boxesFrom(settings))
  const [gapText, setGapText] = useState(() => vbStr(glaDefaults().aprioriGap))
  const [initial, setInitial] = useState<InitialValues>(() =>
    initialValuesOnOpen(outputs.get(names.modelParameters) !== undefined),
  )
  const [apriori, setApriori] = useState<Apriori>(() => ({
    checked: main.constrainByApriori,
    labelVisible: main.constrainByApriori,
    gapVisible: main.constrainByApriori,
  }))
  const [scheduleChecked, setScheduleChecked] = useState(false)
  const [scheduleLabelVisible, setScheduleLabelVisible] = useState(false)
  const [exactLabelVisible, setExactLabelVisible] = useState(settings.exactProportions)
  const [checks, setChecks] = useState<MenuChecks>(MENU_CHECKS_ON_OPEN)
  const [running, setRunning] = useState(false)
  /** VB6 captions the button "&Run GLA" once a run has stopped without closing the window. */
  const [stoppedOnce, setStoppedOnce] = useState(false)
  /** The progress box between jobs ("Learning...", "Learning Cancelled."). */
  const [status, setStatus] = useState('')
  const [report, setReport] = useState<ProgressReport>({ kind: 'learning' })
  const [dialog, setDialog] = useState<Dialog | null>(null)
  // Closing the window (Exit, batch MaxEnt, a finished run) stops a run in progress.
  const job = useLearnerJob()

  const ctx: RunContext = { input, outputs, msgBox }
  const closeDialog = () => setDialog(null)
  const openEditor = (props: Omit<FileEditorWindowProps, 'onClose'>) =>
    setDialog({ kind: 'editor', props })
  const toggle = (key: keyof MenuChecks) => setChecks((c) => ({ ...c, [key]: !c[key] }))
  const selectInitial = (item: InitialItem, label: string | null, extra?: Partial<InitialValues>) =>
    setInitial((s) => ({ ...s, checked: item, choice: INITIAL_CHOICE[item], label, ...extra }))
  const setConstrainByApriori = (on: boolean) => onConstrainByAprioriChange(on)

  // ─── Initial ranking values/weights ─────────────────────────────────────

  async function choosePreviousRun() {
    if (!outputs.get(names.mostRecentRankingValues)) {
      await msgBox(msg.NO_PREVIOUS_RUN_FILE, { icon: 'exclamation' })
      return
    }
    selectInitial('previousRun', msg.CUSTOM_RANK_LABELS.previousRun)
  }

  /** `MakeFileForFullyCustomizedModelParameters`, from the initial-values or the MaxEnt menu. */
  async function editModelParameters(label: string) {
    const name = names.modelParameters
    let text = outputs.get(name)?.text
    if (text === undefined) {
      try {
        text = await modelParametersTemplate(input.text, framework === 'maxent')
      } catch (err) {
        await msgBox(String(err), { icon: 'critical' })
        return
      }
      outputs.write([{ name, text, persist: true }])
    }
    openEditor({
      fileName: name,
      initialText: text,
      onSave: (saved) => outputs.write([{ name, text: saved, persist: true }]),
    })
    selectInitial('fullyCustomized', label, { fullyCustomizedVisible: true })
  }

  function acceptSeparateValues({
    markedness,
    faithfulness,
  }: {
    markedness: number
    faithfulness: number
  }) {
    updateGlaSession({
      customRankCreated: true,
      customRankMark: markedness,
      customRankFaith: faithfulness,
    })
    selectInitial('markFaith', msg.CUSTOM_RANK_LABELS.separateFromDialog, {
      separateVisible: true,
    })
    closeDialog()
  }

  // ─── Learning schedule ──────────────────────────────────────────────────

  function turnCustomScheduleOn() {
    setScheduleChecked(true)
    updateGlaSession({ useCustomSchedule: true })
    setBoxes((b) => ({ ...b, ...CUSTOM_SCHEDULE_BOXES }))
    setScheduleLabelVisible(true)
  }

  function toggleCustomSchedule() {
    if (!scheduleChecked) {
      turnCustomScheduleOn()
      return
    }
    setScheduleChecked(false)
    updateGlaSession({ useCustomSchedule: false })
    setScheduleLabelVisible(false)
    setBoxes(boxesFrom(settings))
  }

  function editCustomSchedule() {
    const name = names.customLearningSchedule
    let text = outputs.get(name)?.text
    if (text === undefined) {
      text = msg.CUSTOM_SCHEDULE_TEMPLATE
      outputs.write([{ name, text, persist: true }])
    }
    openEditor({
      fileName: name,
      initialText: text,
      onSave: (saved) => outputs.write([{ name, text: saved, persist: true }]),
    })
    turnCustomScheduleOn()
  }

  // ─── A priori rankings ──────────────────────────────────────────────────

  async function toggleApriori() {
    if (apriori.checked) {
      setApriori({ checked: false, labelVisible: false, gapVisible: false })
      setConstrainByApriori(false)
    } else if (!outputs.get(names.apriori)) {
      await msgBox(NO_APRIORI_FILE, { icon: 'exclamation' })
    } else {
      setApriori({ checked: true, labelVisible: true, gapVisible: true })
      setConstrainByApriori(true)
    }
  }

  async function makeOrEditApriori() {
    try {
      await makeOrEditAprioriFile({ input, outputs, msgBox, openEditor })
    } catch (err) {
      await msgBox(String(err), { icon: 'critical' })
    }
    // VB6 does not show the "must differ by" box here.
    setApriori((a) => ({ ...a, checked: true, labelVisible: true }))
    setConstrainByApriori(true)
  }

  // ─── Options ────────────────────────────────────────────────────────────

  function toggleExactProportions() {
    if (settings.exactProportions) {
      setSettings({ exactProportions: false })
      setExactLabelVisible(false)
      return
    }
    setSettings({ exactProportions: true })
    setExactLabelVisible(true)
    // VB6 leaves the schedule's label and "(cust.)" boxes as they are.
    setScheduleChecked(false)
    updateGlaSession({ useCustomSchedule: false })
  }

  // ─── Running ────────────────────────────────────────────────────────────

  /** Run `body` with the Run button as Cancel; a run that fails or stops leaves the window open. */
  async function inRun(body: () => Promise<void>) {
    setRunning(true)
    setStatus('Learning...')
    try {
      await body()
    } catch (err) {
      await msgBox(String(err), { icon: 'critical' })
    } finally {
      setRunning(false)
      setStoppedOnce(true)
    }
  }

  /** Run an engine job, reporting its progress; resolves to null if Cancel stopped it. */
  async function runJob<K extends JobName>(
    name: K,
    args: JobArgs<K>,
    progressReport: ProgressReport,
  ): Promise<JobResult<K> | null> {
    setReport(progressReport)
    const outcome = await job.run(name, args)
    if (outcome.status === 'done') return outcome.result
    setStatus('Learning Cancelled.')
    return null
  }

  /** VB6 `RunGLA`. */
  async function runGla() {
    const maxent = framework === 'maxent'
    // A Gaussian prior needs the model parameters file (the menu and label are not updated).
    const choice = checks.gaussianPrior ? InitialRankings.FullyCustomized : initial.choice
    if (checks.gaussianPrior) setInitial((s) => ({ ...s, choice }))
    const { useCustomSchedule } = glaSession()

    await inRun(async () => {
      const testTrials = longFromBox(boxes.test)
      setSettings({ testTrials })

      const duplicates = await askDuplicateHandling(msgBox, input.text)
      if (!duplicates) return

      // VB6 decides on history files from the settings before this run's values are read.
      const historyAllowed = settings.cycles > 0
      if (historyAllowed && !maxent && checks.candidateProbHistory)
        setChecks((c) => ({ ...c, candidateProbHistory: false }))

      const files = await readRunFiles(ctx, {
        initialRankings: choice,
        aprioriGapText: apriori.checked ? gapText : null,
        customSchedule: useCustomSchedule,
      })
      if (!files) return
      if (files.aprioriDropped) setConstrainByApriori(false)

      // `DetermineLearningSchedule`: the boxes, or "(cust.)" again for a custom schedule.
      let { cycles, initialPlasticity, finalPlasticity } = settings
      if (useCustomSchedule) {
        setBoxes((b) => ({ ...b, ...CUSTOM_SCHEDULE_BOXES }))
      } else {
        cycles = longFromBox(boxes.cycles)
        initialPlasticity = vbVal(boxes.upper)
        finalPlasticity = vbVal(boxes.lower)
        setSettings({
          cycles,
          initialPlasticity: toSingle(initialPlasticity),
          finalPlasticity: toSingle(finalPlasticity),
        })
      }

      const { customRankMark, customRankFaith } = glaSession()
      const choices: RunChoices = {
        ...files,
        maxent,
        cycles,
        testTrials,
        initialPlasticity,
        finalPlasticity,
        initialRankings: choice,
        customRankMark,
        customRankFaith,
        negativeWeightsOk: checks.negativeWeights,
        gaussianPrior: checks.gaussianPrior,
        magriUpdateRule: settings.magriUpdateRule,
        exactProportions: settings.exactProportions,
        includeTableaux: settings.includeTableaux,
        duplicates: duplicates.handling,
        aprioriGap: vbVal(gapText),
        history: historyAllowed && checks.history,
        fullHistory: historyAllowed && checks.fullHistory,
        candidateProbHistory: historyAllowed && checks.candidateProbHistory,
        axisMode: main.axisMode,
        sortByHarmony: main.sortByHarmony,
      }
      const result = await runJob('gla', [input.text, glaOptions(input, choices)], {
        kind: 'learning',
      })
      if (!result) return

      // VB6 truncated ResultsFor<name>.htm when the window opened and writes no GLA tables to it.
      outputs.remove([names.html])
      outputs.write(runOutputFiles(input, result))
      await showWarnings(msgBox, result.warnings, [duplicates.prompt])
      onFinished()
    })
  }

  /**
   * VB6 `MultipleRuns`: each run goes through the main window's Rank, which reopens this window
   * (`GLA.Main`), so the runs use the window's opening state: the main window's framework, the
   * remembered settings rather than unsaved edits in the boxes, and the `.frm` menu choices.
   */
  async function runMultiple(count: number) {
    if (running) return
    const maxent = mode === 'maxent'
    const opening = initialValuesOnOpen(outputs.get(names.modelParameters) !== undefined)
    const { useCustomSchedule, customRankMark, customRankFaith } = glaSession()

    await inRun(async () => {
      const duplicates = await askDuplicateHandling(msgBox, input.text)
      if (!duplicates) return
      const defaultGap = vbStr(glaDefaults().aprioriGap)
      const files = await readRunFiles(ctx, {
        initialRankings: opening.choice,
        aprioriGapText: apriori.checked ? defaultGap : null,
        customSchedule: useCustomSchedule,
      })
      if (!files) return
      if (files.aprioriDropped) setConstrainByApriori(false)

      const choices: RunChoices = {
        ...files,
        maxent,
        cycles: settings.cycles,
        testTrials: settings.testTrials,
        initialPlasticity: settings.initialPlasticity,
        finalPlasticity: settings.finalPlasticity,
        initialRankings: opening.choice,
        customRankMark,
        customRankFaith,
        negativeWeightsOk: MENU_CHECKS_ON_OPEN.negativeWeights,
        gaussianPrior: MENU_CHECKS_ON_OPEN.gaussianPrior,
        magriUpdateRule: settings.magriUpdateRule,
        exactProportions: settings.exactProportions,
        includeTableaux: settings.includeTableaux,
        duplicates: duplicates.handling,
        aprioriGap: vbVal(defaultGap),
        // The engine keeps no histories for multiple runs.
        history: false,
        fullHistory: false,
        candidateProbHistory: false,
        axisMode: main.axisMode,
        sortByHarmony: main.sortByHarmony,
      }
      const collated = await runJob(
        'glaMultipleRuns',
        [input.text, count, glaOptions(input, choices)],
        { kind: 'multipleRuns' },
      )
      if (collated === null) return
      outputs.write([{ name: names.collateRuns, text: collated }])
      onFinished()
    })
  }

  function handleRun() {
    if (running) job.cancel()
    else void runGla()
  }

  // ─── Menus ──────────────────────────────────────────────────────────────

  const menus: Menu[] = [
    {
      caption: '&Initial ranking values/weights',
      items: [
        {
          caption: 'Use default initial values (all same)',
          checked: initial.checked === 'allSame',
          onClick: () => selectInitial('allSame', null),
        },
        {
          caption: 'Use separate initial values for Markedness and Faithfulness',
          checked: initial.checked === 'markFaith',
          visible: initial.separateVisible,
          onClick: () => selectInitial('markFaith', msg.CUSTOM_RANK_LABELS.separate),
        },
        {
          caption: 'Use fully customized initial values',
          checked: initial.checked === 'fullyCustomized',
          visible: initial.fullyCustomizedVisible,
          onClick: () => selectInitial('fullyCustomized', msg.CUSTOM_RANK_LABELS.fullyCustomized),
        },
        {
          caption: 'Use results of previous run as initial values',
          checked: initial.checked === 'previousRun',
          onClick: () => void choosePreviousRun(),
        },
        SEPARATOR,
        {
          caption: 'Specify &separate initial values for Markedness and Faithfulness',
          onClick: () => setDialog({ kind: 'initialRankings' }),
        },
        {
          caption: 'Edit file for fully customized initial values',
          onClick: () =>
            void editModelParameters(
              msg.CUSTOM_RANK_LABELS.editedForStochasticOT(names.modelParameters),
            ),
        },
      ],
    },
    {
      caption: '&Learning schedule',
      items: [
        {
          caption: 'Use the &Magri update rule (stochastic OT)',
          checked: settings.magriUpdateRule,
          onClick: () => setSettings((s) => ({ magriUpdateRule: !s.magriUpdateRule })),
        },
        {
          caption: '&Use custom learning schedule from file',
          checked: scheduleChecked,
          onClick: toggleCustomSchedule,
        },
        SEPARATOR,
        { caption: '&Edit file with custom learning schedule', onClick: editCustomSchedule },
      ],
    },
    {
      caption: '&A Priori Rankings',
      items: [
        {
          caption: 'Run GLA constrained by a priori rankings',
          checked: apriori.checked,
          onClick: () => void toggleApriori(),
        },
        SEPARATOR,
        {
          caption: 'Make or edit a file containing a priori rankings',
          onClick: () => void makeOrEditApriori(),
        },
      ],
    },
    {
      caption: '&MaxEnt',
      items: [
        {
          caption: 'Edit file with MaxEnt learning parameters',
          onClick: () => void editModelParameters(msg.CUSTOM_RANK_LABELS.editedForMaxEnt),
        },
        {
          caption: 'Run MaxEnt with Gaussian prior',
          checked: checks.gaussianPrior,
          onClick: () => toggle('gaussianPrior'),
        },
        { caption: 'Run the batch version of MaxEnt', onClick: onOpenBatchMaxEnt },
        {
          caption: 'Allow weights to be negative',
          checked: checks.negativeWeights,
          onClick: () => toggle('negativeWeights'),
        },
      ],
    },
    {
      caption: '&Options',
      items: [
        {
          caption: 'Include tableaux in output file',
          checked: settings.includeTableaux,
          onClick: () => setSettings((s) => ({ includeTableaux: !s.includeTableaux })),
        },
        {
          // No effect in VB6 either: its check is commented out.
          caption: 'Include pairwise ranking probabilities in output',
          checked: checks.pairwise,
          onClick: () => toggle('pairwise'),
        },
        SEPARATOR,
        {
          caption: 'Print file with history of weights/ranking values',
          checked: checks.history,
          onClick: () => toggle('history'),
        },
        {
          caption: 'Print same but more annotations',
          checked: checks.fullHistory,
          onClick: () => toggle('fullHistory'),
        },
        {
          caption: 'Print history of candidate probabilities (MaxEnt only)',
          checked: checks.candidateProbHistory,
          onClick: () => toggle('candidateProbHistory'),
        },
        {
          caption: 'Present data to GLA in exact proportions',
          checked: settings.exactProportions,
          onClick: toggleExactProportions,
        },
        // Hidden and disabled in VB6 (`mnuTestWugOnly`).
        { caption: 'Test wug forms only', checked: false, enabled: false, visible: false },
        {
          caption: 'Multiple runs',
          items: RUN_COUNTS.map((count) => ({
            caption: `${count} runs`,
            onClick: () => void runMultiple(count),
          })),
        },
      ],
    },
    {
      caption: '&Help',
      items: [
        {
          caption: 'View manual as Adobe &PDF file',
          onClick: () => globalThis.open(MANUAL_URL, '_blank', 'noopener'),
        },
        SEPARATOR,
        { caption: 'About OTSoft', onClick: () => setDialog({ kind: 'about' }) },
      ],
    },
  ]

  // ─── Layout ─────────────────────────────────────────────────────────────

  const runCaption = running ? 'Cancel' : stoppedOnce ? '&Run GLA' : '&Run'
  const session = glaSession()

  return (
    <Window
      title={`OTSoft ${VERSION} - ${FRAMEWORK_CAPTION[mode]} - ${input.name}`}
      menus={menus}
      onClose={onClose}
      className="form-window gla-window"
      testId="gla-window"
    >
      <form
        className="form-grid gla-grid"
        onSubmit={(e) => {
          // VB6 `cmdRun.Default`: Enter presses Run (or Cancel).
          e.preventDefault()
          handleRun()
        }}
      >
        <div className="form-column gla-controls">
          <Frame caption="Choose framework">
            <OptionButton
              caption="Compute ranking values for Stochastic OT"
              name="gla-framework"
              checked={framework === 'stochastic'}
              onSelect={() => setFramework('stochastic')}
            />
            <OptionButton
              caption="Compute weights for MaxEnt"
              name="gla-framework"
              checked={framework === 'maxent'}
              onSelect={() => setFramework('maxent')}
            />
          </Frame>
          <TextBox
            label="Number of times to go through forms"
            className="gla-box gla-box--right"
            value={boxes.cycles}
            onChange={(cycles) => setBoxes((b) => ({ ...b, cycles }))}
          />
          <TextBox
            label="Initial  plasticity"
            className="gla-box gla-box--right"
            value={boxes.upper}
            onChange={(upper) => setBoxes((b) => ({ ...b, upper }))}
          />
          <TextBox
            label="Final  plasticity"
            className="gla-box gla-box--right"
            value={boxes.lower}
            onChange={(lower) => setBoxes((b) => ({ ...b, lower }))}
          />
          {apriori.gapVisible && (
            <TextBox
              label="Constraints ranked a priori must differ  by"
              className="gla-box gla-box--center"
              value={gapText}
              onChange={setGapText}
            />
          )}
          <TextBox
            label="Number of times to test grammar"
            className="gla-box gla-box--center"
            value={boxes.test}
            onChange={(test) => setBoxes((b) => ({ ...b, test }))}
          />
          <div className="form-notes gla-status" data-testid="gla-status">
            {exactLabelVisible && <p>{msg.EXACT_PROPORTIONS_LABEL}</p>}
            {scheduleLabelVisible && <p>{msg.CUSTOM_SCHEDULE_LABEL}</p>}
            {initial.label !== null && <p>{initial.label}</p>}
            {apriori.labelVisible && <p>{msg.APRIORI_LABEL}</p>}
          </div>
          <div className="gla-buttons">
            <CommandButton caption="E&xit to main screen" onClick={onClose} />
            <CommandButton caption={runCaption} isDefault type="submit" autoFocus />
          </div>
        </div>
        <div className="form-progress gla-progress" role="status" data-testid="gla-progress">
          {(job.progress && reportText(report, job.progress)) || status}
          {job.progress && (
            <progress
              className="progress-bar"
              value={job.progress.completed}
              max={Math.max(job.progress.total, 1)}
            />
          )}
        </div>
      </form>

      {dialog?.kind === 'editor' && <FileEditorWindow {...dialog.props} onClose={closeDialog} />}
      {dialog?.kind === 'initialRankings' && (
        <InitialRankingsWindow
          markedness={
            session.customRankCreated ? String(session.customRankMark) : DEFAULT_INITIAL_RANKING
          }
          faithfulness={
            session.customRankCreated ? String(session.customRankFaith) : DEFAULT_INITIAL_RANKING
          }
          onOk={acceptSeparateValues}
          onCancel={closeDialog}
        />
      )}
      {dialog?.kind === 'about' && <AboutWindow onClose={closeDialog} />}
    </Window>
  )
}
