import { useCallback, useEffect, useState } from 'react'

import { DEFAULT_INPUT_FILENAME } from '../constants.ts'
import { useDownload } from '../contexts/downloadContext.ts'
import { useEngineJob } from '../hooks/useEngineJob.ts'
import { useLocalStorage, useLocalStorageValue } from '../hooks/useLocalStorage.ts'
import { isAtDefaults, makeOutputFilename } from '../utils.ts'
import {
  AxisMode,
  DuplicateHandling,
  type GlaOptionsInit,
  InitialRankings,
  type JobResult,
  startJob,
} from '../wasm.ts'
import { glaDefaults } from '../wasmDefaults.ts'
import AprioriOptions from './AprioriOptions.tsx'
import DownloadMenu from './DownloadMenu.tsx'
import GlaFrameworkOptions from './gla/GlaFrameworkOptions.tsx'
import GlaInitialRankingsOptions from './gla/GlaInitialRankingsOptions.tsx'
import GlaOptionsGrid from './gla/GlaOptionsGrid.tsx'
import GlaParameterInputs from './gla/GlaParameterInputs.tsx'
import GlaResults from './gla/GlaResults.tsx'
import type { GlaParams, GlaResultState, GlaState } from './gla/types.ts'
import RunButton from './RunButton.tsx'
import RunnerProgressBar from './RunnerProgressBar.tsx'

interface GlaPanelProps {
  tableauText: string
  inputFilename: string | null
  axisMode: AxisMode
  sortByHarmony: boolean
}

/** The previous run's final values and the tableau they belong to. */
interface PreviousRunValues {
  tableauText: string
  values: string
}

const NO_PREVIOUS_RUN: PreviousRunValues = { tableauText: '', values: '' }

/** Text of the initial-values file the chosen option reads (empty when none applies). */
function initialRankingsText(params: GlaParams, previousRunValuesText: string): string {
  const effective =
    params.maxentMode && params.gaussianPrior
      ? InitialRankings.FullyCustomized
      : params.initialRankings
  switch (effective) {
    case InitialRankings.FullyCustomized:
      return params.initialRankingsText
    case InitialRankings.ValuesFromPreviousRun:
      return previousRunValuesText
    case InitialRankings.AllSame:
    case InitialRankings.MarkednessFaithfulness:
      return ''
    default: {
      const unreachable: never = effective
      return unreachable
    }
  }
}

/** The multiple-runs job's result is the `CollateRuns.txt` text, kept as is. */
const keepCollatedRuns = (collated: string) => collated

function GlaPanel({ tableauText, inputFilename, axisMode, sortByHarmony }: GlaPanelProps) {
  const [params, setParams] = useLocalStorage<GlaParams>('otsoft:params:gla', glaDefaults())
  const { multipleRunsCount } = params

  // VB6 keys MostRecentRankingValues.txt by input file name; we key by tableau text so a run
  // of another tableau is never used as initial values.
  const [previousRun, setPreviousRun] = useLocalStorageValue<PreviousRunValues>(
    'otsoft:gla:previousRun',
    NO_PREVIOUS_RUN,
  )
  const previousRunValuesText = previousRun.tableauText === tableauText ? previousRun.values : ''
  const [scheduleError, setScheduleError] = useState<string | null>(null)
  const download = useDownload()

  const buildOpts = useCallback(
    (): GlaOptionsInit => ({
      maxent_mode: params.maxentMode,
      cycles: params.cycles,
      initial_plasticity: params.initialPlasticity,
      final_plasticity: params.finalPlasticity,
      test_trials: params.maxentMode ? 0 : params.testTrials,
      negative_weights_ok: params.negativeWeightsOk,
      gaussian_prior: params.maxentMode && params.gaussianPrior,
      initial_rankings: params.initialRankings,
      custom_rank_mark: params.customRankMark,
      custom_rank_faith: params.customRankFaith,
      initial_rankings_text: initialRankingsText(params, previousRunValuesText),
      magri_update_rule: !params.maxentMode && params.magriUpdateRule,
      exact_proportions: params.exactProportions,
      duplicates: params.mergeDuplicates ? DuplicateHandling.Merge : DuplicateHandling.Ignore,
      include_tableaux: !params.maxentMode && params.includeTableaux,
      axis_mode: axisMode,
      sort_candidates_by_harmony: sortByHarmony,
      ...(params.aprioriText.trim()
        ? { apriori_text: params.aprioriText, apriori_gap: params.aprioriGap }
        : {}),
      input_file_name: inputFilename || DEFAULT_INPUT_FILENAME,
      generate_history: params.generateHistory,
      generate_full_history: params.generateFullHistory,
      generate_candidate_prob_history: params.maxentMode && params.generateCandidateProbHistory,
      ...(params.useCustomSchedule ? { learning_schedule: params.customSchedule } : {}),
    }),
    [params, previousRunValuesText, axisMode, sortByHarmony, inputFilename],
  )

  const start = useCallback(
    (onProgress: (completed: number, total: number) => void) => {
      setScheduleError(null)
      return startJob('gla', [tableauText, buildOpts()], onProgress)
    },
    [tableauText, buildOpts],
  )

  const onResult = useCallback(
    ({ mostRecentRankingValues, ...result }: JobResult<'gla'>): GlaState => {
      // VB6 saves MostRecentRankingValues.txt after every run (`boersma.frm:3623`).
      setPreviousRun({ tableauText, values: mostRecentRankingValues })
      return result
    },
    [tableauText, setPreviousRun],
  )

  const { state: runnerState, run: handleRun } = useEngineJob(start, onResult)

  const startMultipleRuns = useCallback(
    (onProgress: (completed: number, total: number) => void) =>
      startJob('glaMultipleRuns', [tableauText, multipleRunsCount, buildOpts()], onProgress),
    [tableauText, multipleRunsCount, buildOpts],
  )
  const {
    state: multipleRunsState,
    run: handleMultipleRuns,
    reset: resetMultipleRuns,
  } = useEngineJob(startMultipleRuns, keepCollatedRuns)

  // Download and reset when multiple runs completes
  useEffect(() => {
    if (multipleRunsState.status === 'done') {
      void download(multipleRunsState.result, makeOutputFilename(inputFilename, 'CollateRuns'))
      resetMultipleRuns()
    }
  }, [multipleRunsState, download, inputFilename, resetMultipleRuns])

  const result: GlaState | null =
    runnerState.status === 'done'
      ? runnerState.result
      : runnerState.status === 'error'
        ? { error: runnerState.error }
        : null
  const isLoading = runnerState.status === 'running'
  const isLoadingMultiple = multipleRunsState.status === 'running'

  function handleDownload() {
    if (successResult) {
      const suffix = successResult.maxentMode ? 'GLA-MaxEntOutput' : 'GLA-StochasticOTOutput'
      void download(successResult.formattedOutput, makeOutputFilename(inputFilename, suffix))
    }
  }

  const atDefaults = isAtDefaults(params, glaDefaults())
  const successResult: GlaResultState | null =
    result && !result.error ? (result as GlaResultState) : null

  function handleDownloadTabbedOutput() {
    if (successResult) {
      void download(successResult.tabbedOutput, makeOutputFilename(inputFilename, 'TabbedOutput'))
    }
  }

  function handleDownloadHistory() {
    if (successResult?.history) {
      void download(successResult.history, makeOutputFilename(inputFilename, 'History'))
    }
  }

  function handleDownloadFullHistory() {
    if (successResult?.fullHistory) {
      void download(successResult.fullHistory, makeOutputFilename(inputFilename, 'FullHistory'))
    }
  }

  function handleDownloadCandidateProbHistory() {
    if (successResult?.candidateProbHistory) {
      void download(
        successResult.candidateProbHistory,
        makeOutputFilename(inputFilename, 'HistoryOfCandidateProbabilities'),
      )
    }
  }

  return (
    <section className="analysis-panel">
      <div className="panel-header">
        <h2>Gradual Learning Algorithm</h2>
        <span className="panel-number">04</span>
      </div>

      <GlaFrameworkOptions params={params} setParams={setParams} />
      <GlaParameterInputs params={params} setParams={setParams} />
      <GlaOptionsGrid
        params={params}
        setParams={setParams}
        scheduleError={scheduleError}
        setScheduleError={setScheduleError}
      />
      <AprioriOptions params={params} setParams={setParams} testId="gla-apriori-file-input" />
      <GlaInitialRankingsOptions
        params={params}
        setParams={setParams}
        tableauText={tableauText}
        previousRunValuesText={previousRunValuesText}
      />

      <div className="action-bar" data-testid="action-bar">
        <RunButton isLoading={isLoading} onClick={handleRun} label="Run GLA" />
        {result && !result.error && (
          <DownloadMenu
            items={[
              { label: 'Download Results', onClick: handleDownload },
              { label: 'Download Tabbed Output', onClick: handleDownloadTabbedOutput },
              ...(successResult?.history
                ? [{ label: 'Download History', onClick: handleDownloadHistory }]
                : []),
              ...(successResult?.fullHistory
                ? [{ label: 'Download Full History', onClick: handleDownloadFullHistory }]
                : []),
              ...(successResult?.candidateProbHistory
                ? [
                    {
                      label: 'Download Candidate Probability History',
                      onClick: handleDownloadCandidateProbHistory,
                    },
                  ]
                : []),
            ]}
          />
        )}
        <button
          className={`download-button${isLoadingMultiple ? ' primary-button--loading' : ''}`}
          onClick={handleMultipleRuns}
          disabled={isLoadingMultiple}
        >
          <svg
            className="button-icon"
            viewBox="0 0 24 24"
            fill="none"
            stroke="currentColor"
            strokeWidth="2"
            aria-hidden="true"
          >
            <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
            <polyline points="7 10 12 15 17 10"></polyline>
            <line x1="12" y1="15" x2="12" y2="3"></line>
          </svg>
          {multipleRunsState.status === 'running'
            ? `Run ${multipleRunsState.completed}/${multipleRunsState.total}…`
            : `Run ${multipleRunsCount} times & Download`}
        </button>
        <button
          className="reset-button"
          onClick={() => setParams(glaDefaults())}
          disabled={atDefaults}
        >
          <svg
            className="button-icon"
            viewBox="0 0 24 24"
            fill="none"
            stroke="currentColor"
            strokeWidth="2"
            aria-hidden="true"
          >
            <polyline points="1 4 1 10 7 10"></polyline>
            <path d="M3.51 15a9 9 0 1 0 .49-4.99"></path>
          </svg>
          Reset to Defaults
        </button>
      </div>

      <RunnerProgressBar state={runnerState} />
      <RunnerProgressBar state={multipleRunsState} />
      {result?.error && <div className="rcd-status failure">Error running GLA: {result.error}</div>}
      {successResult && <GlaResults result={successResult} inputFilename={inputFilename} />}
    </section>
  )
}

export default GlaPanel
