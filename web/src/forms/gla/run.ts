/**
 * The parts of VB6 `RunGLA` that do not touch the window: reading the files a run needs (with
 * VB6's messages), the engine options, the progress text, and the files a run writes.
 */
import { type InputFile, outputFileNames, outputPath } from '../../session/inputFile.ts'
import type { OutputFile, OutputFiles } from '../../session/outputFiles.tsx'
import type { MsgBoxFn } from '../../ui/msgBox.tsx'
import {
  type AxisMode,
  type DuplicateHandling,
  gla_model_parameters_template,
  type GlaOptionsInit,
  InitialRankings,
  type JobResult,
} from '../../wasm.ts'
import * as msg from './messages.ts'

export interface RunContext {
  input: InputFile
  outputs: OutputFiles
  msgBox: MsgBoxFn
}

/** VB6 `GoodDecimal`: not blank; after an optional "-", digits with at most one point. */
export function isGoodDecimal(text: string): boolean {
  if (text === '') return false
  const body = text.startsWith('-') ? text.slice(1) : text
  return /^\d*(\.\d*)?$/.test(body)
}

export interface RunFilesRequest {
  initialRankings: InitialRankings
  /** The a priori text box, if a priori rankings are on. */
  aprioriGapText: string | null
  customSchedule: boolean
}

export interface RunFiles {
  initialRankingsText: string
  /** Empty: no a priori rankings. */
  aprioriText: string
  /** The a priori file was missing, so VB6 unchecks the main window's a priori item. */
  aprioriDropped: boolean
  /** Empty: the schedule comes from the text boxes. */
  schedule: string
}

/**
 * Read the files a run uses, in VB6's order (`InitialRankingValues`, the a priori checks of
 * `GLAPreliminaries`, `DetermineLearningSchedule`), showing VB6's messages. Resolves to null
 * where VB6 abandons the run.
 */
export async function readRunFiles(
  { input, outputs, msgBox }: RunContext,
  { initialRankings, aprioriGapText, customSchedule }: RunFilesRequest,
): Promise<RunFiles | null> {
  const names = outputFileNames(input.name)
  const missing = async (text: string) => {
    await msgBox(text, { icon: 'exclamation' })
    return null
  }

  let initialRankingsText = ''
  switch (initialRankings) {
    case InitialRankings.AllSame:
    case InitialRankings.MarkednessFaithfulness:
      break
    case InitialRankings.FullyCustomized: {
      const file = outputs.get(names.modelParameters)
      if (!file)
        return missing(msg.noModelParametersFile(outputPath(input.name, names.modelParameters)))
      initialRankingsText = file.text
      break
    }
    case InitialRankings.ValuesFromPreviousRun: {
      const file = outputs.get(names.mostRecentRankingValues)
      if (!file)
        return missing(
          msg.noMostRecentValuesFile(outputPath(input.name, names.mostRecentRankingValues)),
        )
      initialRankingsText = file.text
      break
    }
    default: {
      const unreachable: never = initialRankings
      return unreachable
    }
  }

  let aprioriText = ''
  let aprioriDropped = false
  if (aprioriGapText !== null) {
    if (!isGoodDecimal(aprioriGapText)) return missing(msg.BAD_APRIORI_GAP)
    const file = outputs.get(names.apriori)
    if (file) {
      aprioriText = file.text
    } else {
      await msgBox(msg.NO_APRIORI_FILE_AT_RUN, { icon: 'exclamation' })
      aprioriDropped = true
    }
  }

  let schedule = ''
  if (customSchedule) {
    const file = outputs.get(names.customLearningSchedule)
    if (!file)
      return missing(msg.noCustomScheduleFile(outputPath(input.name, names.customLearningSchedule)))
    schedule = file.text
  }

  return { initialRankingsText, aprioriText, aprioriDropped, schedule }
}

/** Everything a GLA run depends on, as the window has read it. */
export interface RunChoices extends RunFiles {
  maxent: boolean
  /** VB6 `Long`s. */
  cycles: number
  testTrials: number
  initialPlasticity: number
  finalPlasticity: number
  initialRankings: InitialRankings
  customRankMark: number
  customRankFaith: number
  /** The MaxEnt menu's item (VB6 reports `gNegativeWeightsOK`, always False, for Stochastic OT). */
  negativeWeightsOk: boolean
  gaussianPrior: boolean
  magriUpdateRule: boolean
  exactProportions: boolean
  includeTableaux: boolean
  duplicates: DuplicateHandling
  aprioriGap: number
  history: boolean
  fullHistory: boolean
  /** MaxEnt only (VB6 unchecks it at Run for Stochastic OT). */
  candidateProbHistory: boolean
  axisMode: AxisMode
  sortByHarmony: boolean
}

export function glaOptions(input: InputFile, c: RunChoices): GlaOptionsInit {
  return {
    maxent_mode: c.maxent,
    // Rust counts are unsigned; VB6's loops run no times for a negative count.
    cycles: Math.max(c.cycles, 0),
    test_trials: Math.max(c.testTrials, 0),
    initial_plasticity: c.initialPlasticity,
    final_plasticity: c.finalPlasticity,
    initial_rankings: c.initialRankings,
    initial_rankings_text: c.initialRankingsText,
    custom_rank_mark: c.customRankMark,
    custom_rank_faith: c.customRankFaith,
    negative_weights_ok: c.maxent && c.negativeWeightsOk,
    gaussian_prior: c.gaussianPrior,
    magri_update_rule: c.magriUpdateRule,
    exact_proportions: c.exactProportions,
    include_tableaux: c.includeTableaux,
    duplicates: c.duplicates,
    apriori_text: c.aprioriText,
    apriori_gap: c.aprioriGap,
    learning_schedule: c.schedule,
    generate_history: c.history,
    generate_full_history: c.fullHistory,
    generate_candidate_prob_history: c.maxent && c.candidateProbHistory,
    axis_mode: c.axisMode,
    sort_candidates_by_harmony: c.sortByHarmony,
    input_file_name: input.name,
  }
}

/**
 * The progress box during a run (VB6 `GLAReportProgress` and `GLATestGrammar`). The engine
 * counts learning trials, then (Stochastic OT) test trials.
 */
export function progressText(
  completed: number,
  total: number,
  { maxent, testTrials }: { maxent: boolean; testTrials: number },
): string {
  const learningTotal = total - (maxent ? 0 : Math.max(testTrials, 0))
  if (completed < learningTotal || maxent) {
    return `Completed learning cycle # ${Math.min(completed, learningTotal)} / ${learningTotal}`
  }
  return `Testing the grammar...\nCompleted ${completed - learningTotal} test trials / ${testTrials}`
}

/** The multiple-runs progress (VB6 shows each run's own progress). */
export const multipleRunsProgressText = (completed: number, total: number) =>
  `Completed run # ${completed} / ${total}`

/**
 * The `FilesFor<name>` files of a finished run. `MostRecentRankingValues.txt` is kept across
 * page loads, since "Use results of previous run" reads it.
 */
export function runOutputFiles(input: InputFile, result: JobResult<'gla'>): OutputFile[] {
  const names = outputFileNames(input.name)
  const optional: [string, string | undefined][] = [
    [names.history, result.history],
    [names.fullHistory, result.fullHistory],
    [names.candidateProbHistory, result.candidateProbHistory],
    [names.hasse, result.hasseDot],
  ]
  return [
    { name: names.draft, text: result.formattedOutput },
    { name: names.tabbedOutput, text: result.tabbedOutput },
    { name: names.mostRecentRankingValues, text: result.mostRecentRankingValues, persist: true },
    ...optional.flatMap(([name, text]) => (text === undefined ? [] : [{ name, text }])),
  ]
}

/**
 * `MakeFileForFullyCustomizedModelParameters`'s new file. Its Mu/Sigma header columns depend on
 * the framework argument being exactly "MaxEnt", which no caller passes ("StochasticOT",
 * "Maxent"), so they are never written; the starting values follow the option buttons.
 */
export async function modelParametersTemplate(text: string, maxent: boolean): Promise<string> {
  const [plain, withValues] = await Promise.all([
    gla_model_parameters_template(text, false),
    gla_model_parameters_template(text, maxent),
  ])
  const [header] = plain.split('\n')
  return [header, ...withValues.split('\n').slice(1)].join('\n')
}
