import { useCallback, useState } from 'react'

import { DEFAULT_INPUT_FILENAME } from '../constants.ts'
import { useDownload } from '../contexts/downloadContext.ts'
import { useEngineJob } from '../hooks/useEngineJob.ts'
import { useEngineValue } from '../hooks/useEngineValue.ts'
import { useLocalStorage } from '../hooks/useLocalStorage.ts'
import { isAtDefaults, makeOutputFilename } from '../utils.ts'
import {
  AxisMode,
  InitialRankings,
  nhg_initial_weights_template,
  type NhgOptionsInit,
  startJob,
} from '../wasm.ts'
import { nhgDefaults } from '../wasmDefaults.ts'
import AprioriOptions from './AprioriOptions.tsx'
import DownloadMenu from './DownloadMenu.tsx'
import NhgInitialWeightsOptions from './nhg/NhgInitialWeightsOptions.tsx'
import NhgNoiseOptions from './nhg/NhgNoiseOptions.tsx'
import NhgParameterInputs from './nhg/NhgParameterInputs.tsx'
import NhgResults from './nhg/NhgResults.tsx'
import NhgScheduleOptions from './nhg/NhgScheduleOptions.tsx'
import type { NhgParams, NhgResultState, NhgState } from './nhg/types.ts'
import RunButton from './RunButton.tsx'
import RunnerProgressBar from './RunnerProgressBar.tsx'

interface NhgPanelProps {
  tableauText: string
  inputFilename: string | null
  axisMode: AxisMode
  sortByHarmony: boolean
}

function NhgPanel({ tableauText, inputFilename, axisMode, sortByHarmony }: NhgPanelProps) {
  const [params, setParams] = useLocalStorage<NhgParams>('otsoft:params:nhg', nhgDefaults())

  const [scheduleError, setScheduleError] = useState<string | null>(null)
  const download = useDownload()
  const loadTemplate = useCallback(() => nhg_initial_weights_template(tableauText), [tableauText])
  const initialWeightsTemplate = useEngineValue(loadTemplate) ?? ''

  // Weights of the last run, offered as initial weights for the next one (VB6 `MostRecentWeights`).
  const [previousWeights, setPreviousWeights] = useState<{
    tableauText: string
    weights: string
  } | null>(null)
  const previousWeightsText =
    previousWeights?.tableauText === tableauText ? previousWeights.weights : null

  const start = useCallback(
    (onProgress: (completed: number, total: number) => void) => {
      setScheduleError(null)
      const opts: NhgOptionsInit = {
        cycles: params.cycles,
        initial_plasticity: params.initialPlasticity,
        final_plasticity: params.finalPlasticity,
        test_trials: params.testTrials,
        noise_by_cell: params.noiseByCell,
        post_mult_noise: params.postMultNoise,
        noise_for_zero_cells: params.noiseForZeroCells,
        late_noise: params.lateNoise,
        exponential_nhg: params.exponentialNhg,
        demi_gaussians: params.demiGaussians,
        negative_weights_ok: params.negativeWeightsOk,
        resolve_ties_by_skipping: params.resolveTiesBySkipping,
        exact_proportions: params.exactProportions,
        generate_history: params.generateHistory,
        generate_full_history: params.generateFullHistory,
        include_tableaux: params.includeTableaux,
        axis_mode: axisMode,
        sort_candidates_by_harmony: sortByHarmony,
        initial_weights_mode: params.initialWeightsMode,
        initial_weight_mark: params.initialWeightMark,
        initial_weight_faith: params.initialWeightFaith,
        initial_weights_text:
          params.initialWeightsMode === InitialRankings.ValuesFromPreviousRun
            ? (previousWeightsText ?? '')
            : params.initialWeightsText,
        ...(params.aprioriText.trim()
          ? { apriori_text: params.aprioriText, apriori_gap: params.aprioriGap }
          : {}),
        input_file_name: inputFilename || DEFAULT_INPUT_FILENAME,
        ...(params.useCustomSchedule ? { learning_schedule: params.customSchedule } : {}),
      }
      return startJob('nhg', [tableauText, opts], onProgress)
    },
    [tableauText, params, previousWeightsText, axisMode, sortByHarmony, inputFilename],
  )

  const onResult = useCallback(
    (state: NhgResultState): NhgState => {
      setPreviousWeights({ tableauText, weights: state.mostRecentWeights })
      return state
    },
    [tableauText],
  )

  const { state: runnerState, run: handleRun } = useEngineJob(start, onResult)

  const result: NhgState | null =
    runnerState.status === 'done'
      ? runnerState.result
      : runnerState.status === 'error'
        ? { error: runnerState.error }
        : null
  const isLoading = runnerState.status === 'running'

  // Show schedule errors inline when the runner fails with a schedule-related message
  if (runnerState.status === 'error' && runnerState.error.toLowerCase().includes('schedule')) {
    if (!scheduleError) setScheduleError(runnerState.error)
  }

  function handleDownload() {
    if (successResult) {
      void download(successResult.formattedOutput, makeOutputFilename(inputFilename, 'NHGOutput'))
    }
  }

  const atDefaults = isAtDefaults(params, nhgDefaults())
  const successResult: NhgResultState | null =
    result && !result.error ? (result as NhgResultState) : null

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

  function handleDownloadTabbedOutput() {
    if (successResult) {
      void download(successResult.tabbedOutput, makeOutputFilename(inputFilename, 'TabbedOutput'))
    }
  }

  function handleDownloadMostRecentWeights() {
    if (successResult) {
      void download(
        successResult.mostRecentWeights,
        makeOutputFilename(inputFilename, 'MostRecentWeights'),
      )
    }
  }

  return (
    <section className="analysis-panel">
      <div className="panel-header">
        <h2>Noisy Harmonic Grammar</h2>
        <span className="panel-number">04</span>
      </div>

      <NhgParameterInputs params={params} setParams={setParams} />
      <NhgNoiseOptions params={params} setParams={setParams} />
      <NhgScheduleOptions
        params={params}
        setParams={setParams}
        scheduleError={scheduleError}
        setScheduleError={setScheduleError}
      />
      <NhgInitialWeightsOptions
        params={params}
        setParams={setParams}
        template={initialWeightsTemplate}
        previousWeightsAvailable={previousWeightsText !== null}
      />

      <AprioriOptions params={params} setParams={setParams} testId="nhg-apriori-file-input" />

      <div className="action-bar" data-testid="action-bar">
        <RunButton isLoading={isLoading} onClick={handleRun} label="Run Noisy HG" />
        {result && !result.error && (
          <DownloadMenu
            items={[
              { label: 'Download Results', onClick: handleDownload },
              { label: 'Download Tabbed Output', onClick: handleDownloadTabbedOutput },
              { label: 'Download Most Recent Weights', onClick: handleDownloadMostRecentWeights },
              ...(successResult?.history
                ? [{ label: 'Download History', onClick: handleDownloadHistory }]
                : []),
              ...(successResult?.fullHistory
                ? [{ label: 'Download Full History', onClick: handleDownloadFullHistory }]
                : []),
            ]}
          />
        )}
        <button
          className="reset-button"
          onClick={() => setParams(nhgDefaults())}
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
      {result?.error && <div className="rcd-status failure">Error running NHG: {result.error}</div>}
      {successResult && <NhgResults result={successResult} />}
    </section>
  )
}

export default NhgPanel
