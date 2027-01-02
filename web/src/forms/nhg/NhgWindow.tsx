/**
 * VB6 `NoisyHarmonicGrammar` form (`NoisyHarmonicGrammar.frm`), opened by Rank when "Noisy
 * Harmonic Grammar" is chosen.
 *
 * Web counterparts of Windows-only behavior:
 * - Files VB6 opens in Excel/Notepad (initial weights, learning schedule, a priori rankings)
 *   open in a `FileEditorWindow`; the Excel-location MsgBox has no counterpart.
 * - Help ▸ "View manual as Adobe PDF file" opens OTSoft's web page; "View manual as Word
 *   file" and the top-level Exit (which ends OTSoft) are left out.
 *
 * VB6 bugs reproduced: see the comments at `chooseResolveTies`, `toggleExactProportions`,
 * `makeOrEditApriori`, the Customize Initial Rankings OK handler, and `nhgSession`.
 */
import './nhg.css'

import { useState } from 'react'

import { useLocalStorage } from '../../hooks/useLocalStorage.ts'
import { outputFileNames, outputPath } from '../../session/inputFile.ts'
import { type OutputFile, useOutputFiles } from '../../session/outputFiles.tsx'
import { CheckBox, CommandButton, TextBox } from '../../ui/controls.tsx'
import type { Menu } from '../../ui/MenuBar.tsx'
import { SEPARATOR } from '../../ui/MenuBar.tsx'
import { useMsgBox } from '../../ui/msgBox.tsx'
import { Window } from '../../ui/Window.tsx'
import { InitialRankings, nhg_initial_weights_template, type NhgOptionsInit } from '../../wasm.ts'
import { makeOrEditAprioriFile } from '../aprioriFile.ts'
import { AboutWindow } from '../dialogs/AboutWindow.tsx'
import {
  DEFAULT_INITIAL_RANKING,
  InitialRankingsWindow,
} from '../dialogs/InitialRankingsWindow.tsx'
import { FileEditorWindow, type FileEditorWindowProps } from '../FileEditorWindow.tsx'
import {
  GLA_SETTINGS_STORAGE_KEY,
  glaSession,
  type GlaSettings,
  glaSettingsDefaults,
  updateGlaSession,
} from '../gla/settings.ts'
import { useLearnerJob } from '../learnerJob.ts'
import type { LearnerWindowProps } from '../learnerWindows.ts'
import { MANUAL_URL, NO_APRIORI_FILE } from '../main/messages.ts'
import { showWarnings } from '../main/runs.ts'
import { OVERFLOW_MESSAGE, toSingle, vbLong, vbStr, vbVal } from '../vbNumbers.ts'
import * as msg from './messages.ts'
import {
  NHG_SETTINGS_STORAGE_KEY,
  nhgSession,
  type NhgSettings,
  nhgSettingsDefaults,
  updateNhgSession,
} from './settings.ts'

const VERSION = '2.7'

const RUN_CAPTION = '&Run Noisy HG'
/** The caption after a run ends, is cancelled, or fails its checks. */
const RUN_AGAIN_CAPTION = '&Run NHG'
/** The caption after the Exponential NHG caution (no access key). */
const RUN_AFTER_CAUTION_CAPTION = 'Run'
const CANCEL_CAPTION = 'Cancel'

/** What a custom learning schedule puts in the schedule's text boxes. */
const CUSTOM_TEXT = '(cust.)'

/** `Val(txtUpperPlasticity) >= 0.5` stops an Exponential NHG run (frm:1167). */
const EXPONENTIAL_MAX_UPPER_PLASTICITY = 0.5

/** `txtValueThatImplementsAPrioriRankings` `.frm` text; never remembered. */
const APRIORI_GAP_TEXT = '20'

const LEARNING = 'Learning...'
const TESTING = 'Testing the grammar...'
const LEARNING_CANCELLED = 'Learning Cancelled.'

/** `lblCustomRank` captions. */
const CUSTOM_RANK_LABEL = {
  separate: 'Separate initial weights for Markedness and Faithfulness',
  customized: 'Using customized initial weights from file',
  previous: 'Using result of previous run as initial weights',
} as const

/** The Initial rankings menu's four "Use…" items, which act as a radio group. */
type InitialItem = 'default' | 'separate' | 'customized' | 'previous'

interface InitialWeightsState {
  /** The checked "Use…" item. */
  checked: InitialItem
  /** `InitialRankingChoice`: what the run uses (the dialog's OK changes only this). */
  choice: InitialRankings
  /** `lblCustomRank` caption, or null when hidden. */
  label: string | null
  /** "Use fully customized initial weights" is shown. */
  customizedVisible: boolean
}

const CHOICE_OF_ITEM: Record<InitialItem, InitialRankings> = {
  default: InitialRankings.AllSame,
  separate: InitialRankings.MarkednessFaithfulness,
  customized: InitialRankings.FullyCustomized,
  previous: InitialRankings.ValuesFromPreviousRun,
}

/** VB6 `GoodDecimal` (Module1.bas): non-blank, optional leading "-", digits, one "." part. */
const isGoodDecimal = (text: string) => text !== '' && /^-?\d*(\.\d*)?$/.test(text)

/** The schedule text boxes as `Main` fills them: `Trim(Str(global))`. */
function scheduleTexts(s: GlaSettings) {
  return {
    cycles: vbStr(s.cycles),
    upperPlasticity: vbStr(s.initialPlasticity, 'single'),
    lowerPlasticity: vbStr(s.finalPlasticity, 'single'),
    testTrials: vbStr(s.testTrials),
  }
}

type ScheduleTexts = ReturnType<typeof scheduleTexts>

export function NhgWindow({
  input,
  main,
  onFinished,
  onClose,
  onConstrainByAprioriChange,
}: LearnerWindowProps) {
  const outputs = useOutputFiles()
  const msgBox = useMsgBox()
  const job = useLearnerJob()
  const names = outputFileNames(input.name)
  const [shared, setShared] = useLocalStorage<GlaSettings>(
    GLA_SETTINGS_STORAGE_KEY,
    glaSettingsDefaults(),
  )
  const [saved, setSaved] = useLocalStorage<NhgSettings>(
    NHG_SETTINGS_STORAGE_KEY,
    nhgSettingsDefaults(),
  )

  // Text boxes
  const [texts, setTexts] = useState<ScheduleTexts>(() => scheduleTexts(shared))
  const [aprioriGapText, setAprioriGapText] = useState(APRIORI_GAP_TEXT)
  const setText = (field: keyof ScheduleTexts) => (value: string) =>
    setTexts((t) => ({ ...t, [field]: value }))

  // Check boxes (saved at Run, except Exponential, saved on click)
  const [noiseByCell, setNoiseByCell] = useState(saved.noiseByCell)
  const [postMultNoise, setPostMultNoise] = useState(saved.postMultNoise)
  // VB6 restores this one even when it stays hidden, and then runs with it (quirk).
  const [noiseForZeroCells, setNoiseForZeroCells] = useState(saved.noiseForZeroCells)
  const [zeroCellsVisible, setZeroCellsVisible] = useState(saved.postMultNoise)
  const [negativeWeightsOk, setNegativeWeightsOk] = useState(saved.negativeWeightsOk)
  const [lateNoise, setLateNoise] = useState(saved.lateNoise)

  // Initial rankings menu
  const [initial, setInitial] = useState<InitialWeightsState>(() =>
    outputs.get(names.initialRankings)
      ? {
          checked: 'customized',
          choice: InitialRankings.FullyCustomized,
          label: CUSTOM_RANK_LABEL.customized,
          customizedVisible: true,
        }
      : {
          checked: 'default',
          choice: InitialRankings.AllSame,
          label: null,
          customizedVisible: false,
        },
  )

  // Learning schedule menu
  const [customScheduleChecked, setCustomScheduleChecked] = useState(false)
  const [customScheduleLabel, setCustomScheduleLabel] = useState(false)

  // A Priori Rankings menu (mirrors the main window's item)
  const [aprioriChecked, setAprioriChecked] = useState(main.constrainByApriori)
  const [aprioriLabelVisible, setAprioriLabelVisible] = useState(main.constrainByApriori)
  const [aprioriGapVisible, setAprioriGapVisible] = useState(main.constrainByApriori)

  // Options menu
  const [pairwise, setPairwise] = useState(false)
  const [generateHistory, setGenerateHistory] = useState(false)
  const [generateFullHistory, setGenerateFullHistory] = useState(false)
  const [testWugOnly, setTestWugOnly] = useState(false)
  const [demiGaussians, setDemiGaussians] = useState(nhgSession().demiGaussians)
  const [resolveTiesChecked, setResolveTiesChecked] = useState(saved.resolveTiesBySkipping)
  const [resolveTiesEnabled, setResolveTiesEnabled] = useState(true)

  // Run button and progress box
  const [runCaption, setRunCaption] = useState(RUN_CAPTION)
  /** A run is between its Run click and the job's start (its checks may ask questions). */
  const [preparing, setPreparing] = useState(false)
  const [progressText, setProgressText] = useState('')
  /** Test trials of the job in flight, to tell learning from testing in its progress. */
  const [runTestTrials, setRunTestTrials] = useState(0)

  // Windows opened from this one
  const [editor, setEditor] = useState<Omit<FileEditorWindowProps, 'onClose'> | null>(null)
  const [initialRankingsOpen, setInitialRankingsOpen] = useState(false)
  const [aboutOpen, setAboutOpen] = useState(false)

  const editFile = (name: string, text: string) =>
    setEditor({
      fileName: name,
      initialText: text,
      onSave: (edited) => outputs.write([{ name, text: edited, persist: true }]),
    })

  // ─── Initial rankings menu ───────────────────────────────────────────────

  function chooseInitialItem(item: InitialItem, label: string | null) {
    setInitial((s) => ({ ...s, checked: item, choice: CHOICE_OF_ITEM[item], label }))
  }

  async function choosePreviousResults() {
    if (outputs.get(names.mostRecentWeights))
      chooseInitialItem('previous', CUSTOM_RANK_LABEL.previous)
    else await msgBox(msg.NO_PREVIOUS_WEIGHTS)
  }

  /** `MakeFileForFullyCustomizedInitialWeights`: write the template if needed, then edit. */
  async function editInitialWeightsFile() {
    let text = outputs.get(names.initialRankings)?.text
    if (text === undefined) {
      text = await nhg_initial_weights_template(input.text)
      outputs.write([{ name: names.initialRankings, text, persist: true }])
    }
    setInitial({
      checked: 'customized',
      choice: InitialRankings.FullyCustomized,
      label: CUSTOM_RANK_LABEL.customized,
      customizedVisible: true,
    })
    editFile(names.initialRankings, text)
  }

  // ─── Learning schedule menu ──────────────────────────────────────────────

  function turnOnCustomSchedule() {
    setCustomScheduleChecked(true)
    updateNhgSession({ useCustomSchedule: true })
    setTexts((t) => ({
      ...t,
      cycles: CUSTOM_TEXT,
      upperPlasticity: CUSTOM_TEXT,
      lowerPlasticity: CUSTOM_TEXT,
    }))
    setCustomScheduleLabel(true)
  }

  function toggleCustomSchedule() {
    if (!customScheduleChecked) {
      turnOnCustomSchedule()
      return
    }
    setCustomScheduleChecked(false)
    updateNhgSession({ useCustomSchedule: false })
    setCustomScheduleLabel(false)
    setTexts(scheduleTexts(shared))
  }

  function editCustomSchedule() {
    let text = outputs.get(names.customLearningSchedule)?.text
    if (text === undefined) {
      text = msg.CUSTOM_SCHEDULE_TEMPLATE
      outputs.write([{ name: names.customLearningSchedule, text, persist: true }])
    }
    editFile(names.customLearningSchedule, text)
    turnOnCustomSchedule()
  }

  // ─── A Priori Rankings menu ──────────────────────────────────────────────

  function setConstrainByApriori(on: boolean) {
    setAprioriChecked(on)
    onConstrainByAprioriChange(on)
  }

  async function toggleApriori() {
    if (aprioriChecked) {
      setConstrainByApriori(false)
      setAprioriLabelVisible(false)
      setAprioriGapVisible(false)
    } else if (!outputs.get(names.apriori)) {
      await msgBox(NO_APRIORI_FILE)
    } else {
      setConstrainByApriori(true)
      setAprioriLabelVisible(true)
      setAprioriGapVisible(true)
    }
  }

  async function makeOrEditApriori() {
    await makeOrEditAprioriFile({ input, outputs, msgBox, openEditor: setEditor })
    setConstrainByApriori(true)
    // VB6 shows the label only, not the text box and its label (frm:950).
    setAprioriLabelVisible(true)
  }

  // ─── Options menu ────────────────────────────────────────────────────────

  const includeTableaux = shared.includeTableaux
  const exactProportions = shared.exactProportions

  function toggleExactProportions() {
    if (exactProportions) {
      setShared({ exactProportions: false })
      return
    }
    setShared({ exactProportions: true })
    // VB6 turns the custom schedule off but leaves "(cust.)" in the boxes and its label shown,
    // so the next run reads 0 trials from the boxes (frm:1000-1003).
    setCustomScheduleChecked(false)
    updateNhgSession({ useCustomSchedule: false })
  }

  function toggleDemiGaussians() {
    updateNhgSession({ demiGaussians: !demiGaussians })
    setDemiGaussians(!demiGaussians)
  }

  function chooseResolveTies() {
    if (resolveTiesChecked) {
      // VB6 bug: `Let mnuResolveTiesBySkipping = False` sets the menu's default property,
      // Enabled, not Checked: the item stays checked but disabled (frm:1026).
      setResolveTiesEnabled(false)
      setSaved({ resolveTiesBySkipping: false })
    } else {
      setResolveTiesChecked(true)
      setSaved({ resolveTiesBySkipping: true })
    }
  }

  // ─── Check boxes ─────────────────────────────────────────────────────────

  function changePostMultNoise(checked: boolean) {
    setPostMultNoise(checked)
    setZeroCellsVisible(checked)
    if (!checked) setNoiseForZeroCells(false)
  }

  // ─── Run ─────────────────────────────────────────────────────────────────

  /** VB6 `RunNoisyHarmonicGrammar`. The Run button becomes Cancel while the learner runs. */
  async function handleRun() {
    if (job.running) {
      job.cancel()
      return
    }
    if (preparing) return
    setPreparing(true)
    try {
      await runNoisyHarmonicGrammar()
    } finally {
      setPreparing(false)
    }
  }

  async function runNoisyHarmonicGrammar() {
    setRunCaption(CANCEL_CAPTION)
    const giveUp = async (message: string | null, caption = RUN_AGAIN_CAPTION) => {
      if (message !== null) await msgBox(message)
      setRunCaption(caption)
    }

    // ObtainInformationFromMainWindow, then save the check boxes (Form1.SaveUserChoices).
    const testTrials = vbLong(vbVal(texts.testTrials))
    if (testTrials === null) return giveUp(OVERFLOW_MESSAGE)
    setShared({ testTrials })
    setSaved({ lateNoise, negativeWeightsOk, noiseByCell, noiseForZeroCells, postMultNoise })

    if (saved.exponentialNhg && vbVal(texts.upperPlasticity) >= EXPONENTIAL_MAX_UPPER_PLASTICITY) {
      return giveUp(msg.exponentialCaution(texts.upperPlasticity), RUN_AFTER_CAUTION_CAPTION)
    }

    setProgressText(LEARNING)

    // NoisyHarmonicGrammarPreliminaries: each failure leaves "Learning..." in the box.
    let initialWeightsText = ''
    switch (initial.choice) {
      case InitialRankings.AllSame:
      case InitialRankings.MarkednessFaithfulness:
        break
      case InitialRankings.FullyCustomized: {
        const file = outputs.get(names.initialRankings)
        if (!file)
          return giveUp(msg.initialWeightsMissing(outputPath(input.name, names.initialRankings)))
        initialWeightsText = file.text
        break
      }
      case InitialRankings.ValuesFromPreviousRun: {
        const file = outputs.get(names.mostRecentWeights)
        if (!file)
          return giveUp(
            msg.mostRecentWeightsMissing(outputPath(input.name, names.mostRecentWeights)),
          )
        initialWeightsText = file.text
        break
      }
      default: {
        const unreachable: never = initial.choice
        return unreachable
      }
    }

    let aprioriGap = 0
    if (aprioriChecked) {
      if (!isGoodDecimal(aprioriGapText)) return giveUp(msg.BAD_APRIORI_GAP)
      aprioriGap = vbVal(aprioriGapText)
    }

    // DetermineLearningSchedule
    let learningSchedule = ''
    let schedule = { cycles: 0, upper: 0, lower: 0 }
    if (nhgSession().useCustomSchedule) {
      const file = outputs.get(names.customLearningSchedule)
      if (!file)
        return giveUp(
          msg.customScheduleMissing(outputPath(input.name, names.customLearningSchedule)),
        )
      learningSchedule = file.text
      setTexts((t) => ({
        ...t,
        cycles: CUSTOM_TEXT,
        upperPlasticity: CUSTOM_TEXT,
        lowerPlasticity: CUSTOM_TEXT,
      }))
    } else {
      const cycles = vbLong(vbVal(texts.cycles))
      if (cycles === null) return giveUp(OVERFLOW_MESSAGE)
      schedule = {
        cycles,
        upper: toSingle(vbVal(texts.upperPlasticity)),
        lower: toSingle(vbVal(texts.lowerPlasticity)),
      }
      setShared({
        cycles,
        initialPlasticity: schedule.upper,
        finalPlasticity: schedule.lower,
      })
    }

    const customRank = glaSession()
    const opts: NhgOptionsInit = {
      // A negative count runs no stages in VB6.
      cycles: Math.max(0, schedule.cycles),
      initial_plasticity: schedule.upper,
      final_plasticity: schedule.lower,
      test_trials: Math.max(0, testTrials),
      noise_by_cell: noiseByCell,
      post_mult_noise: postMultNoise,
      noise_for_zero_cells: noiseForZeroCells,
      late_noise: lateNoise,
      exponential_nhg: saved.exponentialNhg,
      demi_gaussians: demiGaussians,
      negative_weights_ok: negativeWeightsOk,
      resolve_ties_by_skipping: saved.resolveTiesBySkipping,
      exact_proportions: exactProportions,
      generate_history: generateHistory,
      generate_full_history: generateFullHistory,
      include_tableaux: includeTableaux,
      axis_mode: main.axisMode,
      sort_candidates_by_harmony: main.sortByHarmony,
      initial_weights_mode: initial.choice,
      initial_weight_mark: customRank.customRankMark,
      initial_weight_faith: customRank.customRankFaith,
      initial_weights_text: initialWeightsText,
      apriori_text: aprioriChecked ? (outputs.get(names.apriori)?.text ?? '') : '',
      apriori_gap: aprioriGap,
      input_file_name: input.name,
      learning_schedule: learningSchedule,
    }

    setRunTestTrials(opts.test_trials ?? 0)
    let outcome
    try {
      outcome = await job.run('nhg', [input.text, opts])
    } catch (err) {
      setProgressText('')
      await msgBox(String(err), { icon: 'critical' })
      setRunCaption(RUN_AGAIN_CAPTION)
      return
    }
    setRunCaption(RUN_AGAIN_CAPTION)
    if (outcome.status === 'cancelled') {
      setProgressText(LEARNING_CANCELLED)
      return
    }

    const { result } = outcome
    // VB6 rewrites ResultsFor<name>.htm; the engine has no HTML report for NHG.
    outputs.remove([names.html])
    const files: OutputFile[] = [
      { name: names.draft, text: result.formattedOutput },
      { name: names.tabbedOutput, text: result.tabbedOutput },
      { name: names.mostRecentWeights, text: result.mostRecentWeights, persist: true },
    ]
    if (result.history !== undefined) files.push({ name: names.nhgHistory, text: result.history })
    if (result.fullHistory !== undefined)
      files.push({ name: names.nhgFullHistory, text: result.fullHistory })
    outputs.write(files)
    await showWarnings(msgBox, result.warnings, [])
    onFinished()
  }

  // ─── Menus ───────────────────────────────────────────────────────────────

  const menus: Menu[] = [
    {
      caption: '&Initial rankings',
      items: [
        {
          caption: 'Use default initial weights (all zero)',
          checked: initial.checked === 'default',
          onClick: () => chooseInitialItem('default', null),
        },
        {
          caption: 'Use separate initial weights for Markedness and Faithfulness',
          visible: false,
          checked: initial.checked === 'separate',
          onClick: () => chooseInitialItem('separate', CUSTOM_RANK_LABEL.separate),
        },
        {
          caption: 'Use fully customized initial weights',
          visible: initial.customizedVisible,
          checked: initial.checked === 'customized',
          onClick: () => chooseInitialItem('customized', CUSTOM_RANK_LABEL.customized),
        },
        {
          caption: 'Use results of previous run as initial weights',
          checked: initial.checked === 'previous',
          onClick: () => void choosePreviousResults(),
        },
        SEPARATOR,
        {
          caption: 'Specify &separate initial weights for Markedness and Faithfulness',
          onClick: () => setInitialRankingsOpen(true),
        },
        {
          caption: 'Edit file for fully customized initial weights',
          onClick: () => void editInitialWeightsFile(),
        },
      ],
    },
    {
      caption: '&Learning schedule',
      items: [
        {
          caption: '&Use custom learning schedule from file',
          checked: customScheduleChecked,
          onClick: toggleCustomSchedule,
        },
        SEPARATOR,
        { caption: '&Edit file with custom learning schedule', onClick: editCustomSchedule },
      ],
    },
    {
      caption: 'A Priori Rankings',
      items: [
        {
          caption: 'Run GLA constrained by a priori rankings',
          checked: aprioriChecked,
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
      caption: '&Options',
      items: [
        {
          caption: 'Include tableaux in output file',
          checked: includeTableaux,
          onClick: () => setShared({ includeTableaux: !includeTableaux }),
        },
        {
          // No effect on the run (VB6 never reads it).
          caption: 'Include pairwise ranking probabilities in output',
          checked: pairwise,
          onClick: () => setPairwise(!pairwise),
        },
        SEPARATOR,
        {
          caption: 'Print file with history of ranking values',
          checked: generateHistory,
          onClick: () => setGenerateHistory(!generateHistory),
        },
        {
          caption: 'Print file with history of all actions ',
          checked: generateFullHistory,
          onClick: () => setGenerateFullHistory(!generateFullHistory),
        },
        {
          caption: 'Present data to GLA in exact proportions',
          checked: exactProportions,
          onClick: toggleExactProportions,
        },
        {
          // No effect in NHG (its uses are commented out in VB6).
          caption: 'Test wug forms only',
          checked: testWugOnly,
          onClick: () => setTestWugOnly(!testWugOnly),
        },
        {
          caption: 'Use positive demi-Gaussians',
          checked: demiGaussians,
          onClick: toggleDemiGaussians,
        },
        {
          caption: 'Resolve ties by skipping trial',
          checked: resolveTiesChecked,
          enabled: resolveTiesEnabled,
          onClick: chooseResolveTies,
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
        { caption: 'About OTSoft', onClick: () => setAboutOpen(true) },
      ],
    },
  ]

  // ─── Layout ──────────────────────────────────────────────────────────────

  const progress = job.progress
  const testing = progress !== null && progress.completed > progress.total - runTestTrials
  const customRank = glaSession()

  return (
    <Window
      title={`OTSoft ${VERSION} - Noisy Harmonic Grammar - ${input.name}`}
      menus={menus}
      onClose={onClose}
      className="form-window nhg-window"
      testId="nhg-window"
    >
      <form
        className="nhg-grid"
        onSubmit={(e) => {
          e.preventDefault()
          void handleRun()
        }}
      >
        <div className="nhg-controls">
          <TextBox
            label="Number of times to go through forms"
            value={texts.cycles}
            onChange={setText('cycles')}
          />
          <CheckBox
            caption="Apply noise  by tableau cell, not by constraint"
            checked={noiseByCell}
            onChange={setNoiseByCell}
          />
          <CheckBox
            caption="Apply noise after multiplication of weights by violations"
            checked={postMultNoise}
            onChange={changePostMultNoise}
          />
          {zeroCellsVisible && (
            <CheckBox
              caption="Include noise even in cells that have no violation"
              checked={noiseForZeroCells}
              onChange={setNoiseForZeroCells}
            />
          )}
          <CheckBox
            caption="Allow constraint weights to go negative"
            checked={negativeWeightsOk}
            onChange={setNegativeWeightsOk}
          />
          <CheckBox
            caption="Add noise to candidates, after harmony calculation"
            checked={lateNoise}
            onChange={setLateNoise}
          />
          <CheckBox
            caption="Employ Exponential HNG"
            checked={saved.exponentialNhg}
            onChange={(exponentialNhg) => setSaved({ exponentialNhg })}
          />
          <TextBox
            label="Initial  plasticity"
            value={texts.upperPlasticity}
            onChange={setText('upperPlasticity')}
          />
          <TextBox
            label="Final  plasticity"
            value={texts.lowerPlasticity}
            onChange={setText('lowerPlasticity')}
          />
          {aprioriGapVisible && (
            <TextBox
              label="Constraints ranked a priori must differ  by"
              value={aprioriGapText}
              onChange={setAprioriGapText}
            />
          )}
          <TextBox
            label="Number of times to test grammar"
            value={texts.testTrials}
            onChange={setText('testTrials')}
          />
          <div className="form-notes nhg-notes">
            {exactProportions && <span>Learning data presented in exact proportions</span>}
            {customScheduleLabel && <span>Customized learning schedule in effect</span>}
            {initial.label !== null && <span>{initial.label}</span>}
            {aprioriLabelVisible && <span>A priori rankings in effect</span>}
          </div>
          <div className="nhg-buttons">
            <CommandButton caption="E&xit to main screen" onClick={onClose} />
            <CommandButton caption={runCaption} type="submit" isDefault />
          </div>
        </div>
        <div className="form-progress nhg-progress" role="status" data-testid="nhg-progress">
          {progress !== null ? (testing ? TESTING : LEARNING) : progressText}
          {progress !== null && (
            <progress
              className="progress-bar"
              value={progress.completed}
              max={Math.max(progress.total, 1)}
            />
          )}
        </div>
      </form>

      {editor && <FileEditorWindow {...editor} onClose={() => setEditor(null)} />}
      {initialRankingsOpen && (
        <InitialRankingsWindow
          markedness={
            customRank.customRankCreated
              ? String(customRank.customRankMark)
              : DEFAULT_INITIAL_RANKING
          }
          faithfulness={
            customRank.customRankCreated
              ? String(customRank.customRankFaith)
              : DEFAULT_INITIAL_RANKING
          }
          onOk={({ markedness, faithfulness }) => {
            updateGlaSession({
              customRankCreated: true,
              customRankMark: markedness,
              customRankFaith: faithfulness,
            })
            // VB6 bug: the dialog updates the GLA window's menu and label, not this window's;
            // only the run's choice changes (frmInitialRankings.frm:150-170).
            setInitial((s) => ({ ...s, choice: InitialRankings.MarkednessFaithfulness }))
            setInitialRankingsOpen(false)
          }}
          onCancel={() => setInitialRankingsOpen(false)}
        />
      )}
      {aboutOpen && <AboutWindow onClose={() => setAboutOpen(false)} />}
    </Window>
  )
}
