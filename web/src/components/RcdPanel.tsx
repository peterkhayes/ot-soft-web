import { useState } from 'react'

import { DEFAULT_INPUT_FILENAME } from '../constants.ts'
import { useDownload } from '../contexts/downloadContext.ts'
import { useLocalStorage } from '../hooks/useLocalStorage.ts'
import { isAtDefaults, makeOutputFilename } from '../utils.ts'
import {
  AxisMode,
  type ClassicalInput,
  format_classical_html_output,
  format_classical_output,
  format_sorted_input_file,
  format_stringency_relations_output,
  type FredOptionsInit,
  run_classical,
} from '../wasm.ts'
import { rcdDefaults } from '../wasmDefaults.ts'
import DownloadMenu from './DownloadMenu.tsx'
import RcdOptions from './rcd/RcdOptions.tsx'
import RcdResults from './rcd/RcdResults.tsx'
import {
  ALGORITHM_LABELS,
  type RcdParams,
  type RcdResultState,
  type RcdState,
} from './rcd/types.ts'

interface RcdPanelProps {
  tableauText: string
  inputFilename: string | null
  axisMode?: AxisMode
  sortByHarmony?: boolean
}

function RcdPanel({
  tableauText,
  inputFilename,
  axisMode = AxisMode.SwitchAll,
  sortByHarmony = true,
}: RcdPanelProps) {
  const [rcdResult, setRcdResult] = useState<RcdState | null>(null)
  const [params, setParams] = useLocalStorage<RcdParams>('otsoft:params:rcd', rcdDefaults())
  const { algorithm, includeFred, useMib, showDetails, includeMiniTableaux, diagnostics } = params
  const [aprioriText, setAprioriText] = useState<string>('')
  const [showApriori, setShowApriori] = useState(false)
  const [isLoading, setIsLoading] = useState(false)
  const download = useDownload()

  const atDefaults = isAtDefaults(params, rcdDefaults())
  const input: ClassicalInput = {
    algorithm,
    text: tableauText,
    filename: inputFilename || DEFAULT_INPUT_FILENAME,
    apriori: aprioriText,
  }
  const fredOpts: FredOptionsInit = {
    include_fred: includeFred,
    use_mib: useMib,
    show_details: showDetails,
    include_mini_tableaux: includeMiniTableaux,
    diagnostics,
    axis_mode: axisMode,
    sort_candidates_by_harmony: sortByHarmony,
  }

  async function handleRun() {
    setIsLoading(true)
    try {
      setRcdResult(await run_classical(input, { includeFred, useMib }))
    } catch (err) {
      console.error('Algorithm error:', err)
      setRcdResult({ error: String(err) })
    } finally {
      setIsLoading(false)
    }
  }

  function handleDownload() {
    void download(
      format_classical_output(input, fredOpts),
      makeOutputFilename(inputFilename, 'Output'),
    )
  }

  function handleDownloadHtml() {
    void download(
      format_classical_html_output(input, fredOpts),
      makeOutputFilename(inputFilename, 'Output', '.html'),
      { html: true },
    )
  }

  function handleDownloadLog() {
    if (rcdResult?.log) {
      void download(rcdResult.log, makeOutputFilename(inputFilename, 'HowIRanked'))
    }
  }

  function handleDownloadSortedInput() {
    void download(
      format_sorted_input_file(input, sortByHarmony, fredOpts),
      makeOutputFilename(inputFilename, 'Sorted'),
    )
  }

  function handleDownloadStringency() {
    // VB6 names the file "StringencyRelationsAmongContraintsFor<file>.txt" (sic), using the input name without its suffix.
    const baseName = (inputFilename ?? 'tableau').replace(/\.[^.]+$/, '')
    void download(
      format_stringency_relations_output(tableauText),
      `StringencyRelationsAmongContraintsFor${baseName}.txt`,
    )
  }

  return (
    <section className="analysis-panel">
      <div className="panel-header">
        <h2>Constraint Ranking</h2>
        <span className="panel-number">04</span>
      </div>

      <RcdOptions
        params={params}
        setParams={setParams}
        aprioriText={aprioriText}
        setAprioriText={setAprioriText}
        showApriori={showApriori}
        setShowApriori={setShowApriori}
      />

      <div className="action-bar" data-testid="action-bar">
        <button
          className={`primary-button${isLoading ? ' primary-button--loading' : ''}`}
          onClick={() => void handleRun()}
          disabled={isLoading}
        >
          {isLoading ? (
            <svg
              className="button-icon"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="2"
              strokeLinecap="round"
              strokeLinejoin="round"
              aria-hidden="true"
            >
              <path d="M5 22h14" />
              <path d="M5 2h14" />
              <path d="M17 22v-4.172a2 2 0 0 0-.586-1.414L12 12l-4.414 4.414A2 2 0 0 0 7 17.828V22" />
              <path d="M7 2v4.172a2 2 0 0 0 .586 1.414L12 12l4.414-4.414A2 2 0 0 0 17 6.172V2" />
            </svg>
          ) : (
            <svg
              className="button-icon"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="2"
              aria-hidden="true"
            >
              <polygon points="5 3 19 12 5 21 5 3"></polygon>
            </svg>
          )}
          Run {ALGORITHM_LABELS[algorithm]} Algorithm
        </button>
        {rcdResult && !rcdResult.error && (
          <DownloadMenu
            items={[
              { label: 'Download Results', onClick: handleDownload },
              { label: 'Download HTML', onClick: handleDownloadHtml },
              { label: 'Download Sorted Input', onClick: handleDownloadSortedInput },
              { label: 'Download Stringency Relations', onClick: handleDownloadStringency },
              { label: 'Download Log', onClick: handleDownloadLog },
            ]}
          />
        )}
        <button
          className="reset-button"
          onClick={() => setParams(rcdDefaults())}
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

      {rcdResult &&
        (rcdResult.error ? (
          <div className="rcd-status failure">Error running algorithm: {rcdResult.error}</div>
        ) : (
          <RcdResults result={rcdResult as RcdResultState} inputFilename={inputFilename} />
        ))}
    </section>
  )
}

export default RcdPanel
