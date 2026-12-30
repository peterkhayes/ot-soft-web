import { useCallback, useMemo, useState } from 'react'

import { DEFAULT_INPUT_FILENAME } from '../constants.ts'
import { useDownload } from '../contexts/downloadContext.ts'
import { useEngineJob } from '../hooks/useEngineJob.ts'
import { useLocalStorage } from '../hooks/useLocalStorage.ts'
import { makeOutputFilename } from '../utils.ts'
import {
  AxisMode,
  DuplicateHandling,
  format_compact_sum_output,
  format_factorial_typology_output,
  format_ft_sum,
  format_torder_file,
  type FtOptionsInit,
  startJob,
} from '../wasm.ts'
import { ftDefaults } from '../wasmDefaults.ts'
import DownloadMenu from './DownloadMenu.tsx'
import FtOptionsComponent from './ft/FtOptions.tsx'
import FtResults from './ft/FtResults.tsx'
import type { FtParams, FtResultData, FtState } from './ft/types.ts'
import RunButton from './RunButton.tsx'
import RunnerProgressBar from './RunnerProgressBar.tsx'

interface FactorialTypologyPanelProps {
  tableauText: string
  inputFilename: string | null
  axisMode: AxisMode
  sortByHarmony: boolean
}

const wrapResult = (data: FtResultData): FtState => ({ data })

function FactorialTypologyPanel({
  tableauText,
  inputFilename,
  axisMode,
  sortByHarmony,
}: FactorialTypologyPanelProps) {
  const [params, setParams] = useLocalStorage<FtParams>('otsoft:params:ft', ftDefaults())
  const download = useDownload()
  const { includeFtsum, includeCompactSum } = params
  const [aprioriText, setAprioriText] = useState('')
  const [showApriori, setShowApriori] = useState(false)
  const filename = inputFilename || DEFAULT_INPUT_FILENAME

  const opts = useMemo(
    (): FtOptionsInit => ({
      include_full_listing: params.includeFullListing,
      include_tableaux: params.includeTableaux,
      duplicates: params.mergeDuplicates ? DuplicateHandling.Merge : DuplicateHandling.Ignore,
      include_fred: params.includeFred,
      use_mib: params.useMib,
      show_details: params.showDetails,
      include_mini_tableaux: params.includeMiniTableaux,
      axis_mode: axisMode,
      sort_candidates_by_harmony: sortByHarmony,
    }),
    [params, axisMode, sortByHarmony],
  )

  const start = useCallback(
    (onProgress: (completed: number, total: number) => void) =>
      startJob('factorialTypology', [tableauText, filename, aprioriText, opts], onProgress),
    [tableauText, filename, aprioriText, opts],
  )

  const { state: runnerState, run: handleRun } = useEngineJob(start, wrapResult)

  const result: FtState | null =
    runnerState.status === 'done'
      ? runnerState.result
      : runnerState.status === 'error'
        ? { error: runnerState.error }
        : null
  const isLoading = runnerState.status === 'running'

  const successResult: FtResultData | null = result && !result.error ? (result.data ?? null) : null

  function handleDownload() {
    void download(
      format_factorial_typology_output(tableauText, filename, aprioriText, opts),
      makeOutputFilename(inputFilename, 'FactorialTypology'),
    )
  }

  /** Download one of the tab-delimited side files VB6 writes next to the FT results. */
  function downloadSideFile(
    suffix: string,
    format: (text: string, apriori: string, opts: FtOptionsInit) => Promise<string>,
  ) {
    void download(format(tableauText, aprioriText, opts), makeOutputFilename(inputFilename, suffix))
  }

  return (
    <section className="analysis-panel">
      <div className="panel-header">
        <h2>Factorial Typology</h2>
        <span className="panel-number">05</span>
      </div>

      <FtOptionsComponent
        params={params}
        setParams={setParams}
        aprioriText={aprioriText}
        setAprioriText={setAprioriText}
        showApriori={showApriori}
        setShowApriori={setShowApriori}
      />

      <div className="action-bar" data-testid="action-bar">
        <RunButton isLoading={isLoading} onClick={handleRun} label="Run Factorial Typology" />

        {successResult && (
          <DownloadMenu
            items={[
              { label: 'Download Results', onClick: handleDownload },
              {
                label: 'Download TOrder',
                onClick: () => downloadSideFile('TOrder', format_torder_file),
              },
              ...(includeFtsum
                ? [
                    {
                      label: 'Download FTSum',
                      onClick: () => downloadSideFile('FTSum', format_ft_sum),
                    },
                  ]
                : []),
              ...(includeCompactSum
                ? [
                    {
                      label: 'Download CompactSum',
                      onClick: () => downloadSideFile('CompactSum', format_compact_sum_output),
                    },
                  ]
                : []),
            ]}
          />
        )}
      </div>

      <RunnerProgressBar state={runnerState} />
      {result?.error && (
        <div className="rcd-status failure">Error running Factorial Typology: {result.error}</div>
      )}

      {successResult && <FtResults result={successResult} />}
    </section>
  )
}

export default FactorialTypologyPanel
