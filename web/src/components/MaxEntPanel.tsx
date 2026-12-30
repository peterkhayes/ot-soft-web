import { useCallback } from 'react'

import { DEFAULT_INPUT_FILENAME } from '../constants.ts'
import { useDownload } from '../contexts/downloadContext.ts'
import { useEngineJob } from '../hooks/useEngineJob.ts'
import { useLocalStorage } from '../hooks/useLocalStorage.ts'
import { isAtDefaults, makeOutputFilename } from '../utils.ts'
import {
  format_maxent_output,
  type MaxEntOptionsInit,
  startJob,
  type TableauData,
} from '../wasm.ts'
import { maxentDefaults } from '../wasmDefaults.ts'
import DownloadMenu, { type DownloadMenuItem } from './DownloadMenu.tsx'
import MaxEntOptionsComponent from './maxent/MaxEntOptions.tsx'
import MaxEntParameterInputs from './maxent/MaxEntParameterInputs.tsx'
import MaxEntResults from './maxent/MaxEntResults.tsx'
import type { MaxEntParams, MaxEntResultState, MaxEntState } from './maxent/types.ts'
import RunButton from './RunButton.tsx'
import RunnerProgressBar from './RunnerProgressBar.tsx'

interface MaxEntPanelProps {
  tableau: TableauData
  tableauText: string
  inputFilename: string | null
}

function toOptions(params: MaxEntParams): MaxEntOptionsInit {
  return {
    iterations: params.iterations,
    weight_min: params.weightMin,
    weight_max: params.weightMax,
    use_prior: params.usePrior,
    sigma_squared: params.sigmaSquared,
    generate_history: params.generateHistory,
    generate_output_prob_history: params.generateOutputProbHistory,
    sort_by_weight: params.sortByWeight,
    decimal_places_text: params.decimalPlaces,
  }
}

const keepResult = (result: MaxEntResultState): MaxEntState => result

function MaxEntPanel({ tableau, tableauText, inputFilename }: MaxEntPanelProps) {
  const [params, setParams] = useLocalStorage<MaxEntParams>(
    'otsoft:params:maxent',
    maxentDefaults(),
  )
  const download = useDownload()

  const start = useCallback(
    (onProgress: (completed: number, total: number) => void) =>
      startJob('maxent', [tableauText, toOptions(params)], onProgress),
    [tableauText, params],
  )
  const { state: runnerState, run: handleRun } = useEngineJob(start, keepResult)

  const result: MaxEntState | null =
    runnerState.status === 'done'
      ? runnerState.result
      : runnerState.status === 'error'
        ? { error: runnerState.error }
        : null
  const isLoading = runnerState.status === 'running'

  function handleDownload() {
    void download(
      format_maxent_output(tableauText, inputFilename || DEFAULT_INPUT_FILENAME, toOptions(params)),
      makeOutputFilename(inputFilename, 'MaxEntOutput'),
    )
  }

  const atDefaults = isAtDefaults(params, maxentDefaults())
  const constraintAbbrevs = tableau.constraints.map((c) => c.abbrev)
  const successResult: MaxEntResultState | null =
    result && !result.error ? (result as MaxEntResultState) : null

  function handleDownloadHistory() {
    if (successResult?.history) {
      void download(successResult.history, makeOutputFilename(inputFilename, 'HistoryOfWeights'))
    }
  }

  function handleDownloadOutputProbHistory() {
    if (successResult?.outputProbHistory) {
      void download(
        successResult.outputProbHistory,
        makeOutputFilename(inputFilename, 'HistoryOfOutputProbabilities'),
      )
    }
  }

  return (
    <section className="analysis-panel">
      <div className="panel-header">
        <h2>Maximum Entropy</h2>
        <span className="panel-number">04</span>
      </div>

      <MaxEntParameterInputs params={params} setParams={setParams} />
      <MaxEntOptionsComponent params={params} setParams={setParams} />

      <div className="action-bar" data-testid="action-bar">
        <RunButton isLoading={isLoading} onClick={handleRun} label="Run MaxEnt" />
        {result && !result.error && (
          <DownloadMenu
            items={[
              { label: 'Download Results', onClick: handleDownload },
              ...(successResult?.history
                ? [{ label: 'Download History', onClick: handleDownloadHistory }]
                : []),
              ...(successResult?.outputProbHistory
                ? [
                    {
                      label: 'Download Output Probability History',
                      onClick: handleDownloadOutputProbHistory,
                    } satisfies DownloadMenuItem,
                  ]
                : []),
            ]}
          />
        )}
        <button
          className="reset-button"
          onClick={() => setParams(maxentDefaults())}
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
      {result?.error && (
        <div className="rcd-status failure">Error running MaxEnt: {result.error}</div>
      )}
      {successResult && (
        <MaxEntResults result={successResult} constraintAbbrevs={constraintAbbrevs} />
      )}
    </section>
  )
}

export default MaxEntPanel
