import { useCallback, useState } from 'react'

import type { Tableau } from '../../pkg/ot_soft.js'
import { useDownload } from '../contexts/downloadContext.ts'
import { useChunkedRunner } from '../hooks/useChunkedRunner.ts'
import { useLocalStorage } from '../hooks/useLocalStorage.ts'
import { makeOutputFilename } from '../utils.ts'
import {
  AxisMode,
  DuplicateHandling,
  format_compact_sum_output,
  format_factorial_typology_output,
  format_ft_sum,
  format_torder_file,
  FtOptions,
  FtRunner,
} from '../wasm.ts'
import { ftDefaults } from '../wasmDefaults.ts'
import DownloadMenu from './DownloadMenu.tsx'
import FtOptionsComponent from './ft/FtOptions.tsx'
import FtResults from './ft/FtResults.tsx'
import type { FtParams, FtResultData, FtState, FtTOrderEntry, FtWinnersRow } from './ft/types.ts'
import RunButton from './RunButton.tsx'
import RunnerProgressBar from './RunnerProgressBar.tsx'

interface FactorialTypologyPanelProps {
  tableau: Tableau
  tableauText: string
  inputFilename: string | null
  axisMode: AxisMode
  sortByHarmony: boolean
}

function FactorialTypologyPanel({
  tableau,
  tableauText,
  inputFilename,
  axisMode,
  sortByHarmony,
}: FactorialTypologyPanelProps) {
  const [params, setParams] = useLocalStorage<FtParams>('otsoft:params:ft', ftDefaults())
  const download = useDownload()
  const { mergeDuplicates, includeFtsum, includeCompactSum } = params
  const [aprioriText, setAprioriText] = useState('')
  const [showApriori, setShowApriori] = useState(false)

  // Built on demand and freed by the caller: WASM heap objects have no cleanup phase in useMemo.
  const buildOpts = useCallback((): FtOptions => {
    const opts = new FtOptions()
    opts.include_full_listing = params.includeFullListing
    opts.include_tableaux = params.includeTableaux
    opts.duplicates = mergeDuplicates ? DuplicateHandling.Merge : DuplicateHandling.Ignore
    opts.include_fred = params.includeFred
    opts.use_mib = params.useMib
    opts.show_details = params.showDetails
    opts.include_mini_tableaux = params.includeMiniTableaux
    opts.axis_mode = axisMode
    opts.sort_candidates_by_harmony = sortByHarmony
    return opts
  }, [params, mergeDuplicates, axisMode, sortByHarmony])

  const createRunner = useCallback(() => {
    const opts = buildOpts()
    try {
      return new FtRunner(tableauText, inputFilename || 'tableau.txt', aprioriText, opts)
    } finally {
      opts.free()
    }
  }, [tableauText, inputFilename, aprioriText, buildOpts])

  const extractResult = useCallback(
    (runner: FtRunner): FtState => {
      const ftResult = runner.take_result()
      // With merged duplicates the result's candidate indices refer to the merged tableau.
      const source = mergeDuplicates
        ? tableau.with_duplicates_handled(DuplicateHandling.Merge)
        : tableau
      const patternCount = ftResult.pattern_count()
      const formCount = source.form_count()
      const constraintCount = source.constraint_count()

      const formInputs: string[] = []
      for (let fi = 0; fi < formCount; fi++) {
        formInputs.push(source.get_form(fi)!.input)
      }

      const patterns: { candidates: string[]; isWinner: boolean[] }[] = []
      for (let pi = 0; pi < patternCount; pi++) {
        const candidates: string[] = []
        const isWinner: boolean[] = []
        for (let fi = 0; fi < formCount; fi++) {
          const ci = ftResult.get_pattern_candidate(pi, fi) ?? 0
          const form = source.get_form(fi)!
          const cand = form.get_candidate(ci)!
          candidates.push(cand.form)
          isWinner.push(cand.frequency > 0)
        }
        patterns.push({ candidates, isWinner })
      }

      const winners: FtWinnersRow[] = []
      for (let fi = 0; fi < formCount; fi++) {
        const form = source.get_form(fi)!
        const row: FtWinnersRow = { formInput: form.input, candidates: [] }
        for (let ci = 0; ci < form.candidate_count(); ci++) {
          const cand = form.get_candidate(ci)!
          row.candidates.push({
            form: cand.form,
            isWinner: cand.frequency > 0,
            derivable: ftResult.is_candidate_derivable(fi, ci),
          })
        }
        winners.push(row)
      }

      const torder: FtTOrderEntry[] = []
      for (let i = 0; i < ftResult.torder_count(); i++) {
        const impFi = ftResult.get_torder_implicator_form(i)
        const impCi = ftResult.get_torder_implicator_candidate(i)
        const tedFi = ftResult.get_torder_implicated_form(i)
        const tedCi = ftResult.get_torder_implicated_candidate(i)
        torder.push({
          implicatorInput: source.get_form(impFi)!.input,
          implicatorCandidate: source.get_form(impFi)!.get_candidate(impCi)!.form,
          implicatedInput: source.get_form(tedFi)!.input,
          implicatedCandidate: source.get_form(tedFi)!.get_candidate(tedCi)!.form,
        })
      }

      const alwaysWinners: { input: string; candidate: string }[] = []
      for (const row of winners) {
        const derivable = row.candidates.filter((c) => c.derivable)
        if (derivable.length === 1) {
          alwaysWinners.push({ input: row.formInput, candidate: derivable[0].form })
        }
      }

      const implicatorKeys = new Set<string>()
      for (let i = 0; i < ftResult.torder_count(); i++) {
        implicatorKeys.add(
          `${ftResult.get_torder_implicator_form(i)}:${ftResult.get_torder_implicator_candidate(i)}`,
        )
      }
      const nonImplicators: { input: string; candidate: string }[] = []
      for (let fi = 0; fi < formCount; fi++) {
        const form = source.get_form(fi)!
        for (let ci = 0; ci < form.candidate_count(); ci++) {
          if (!implicatorKeys.has(`${fi}:${ci}`)) {
            nonImplicators.push({ input: form.input, candidate: form.get_candidate(ci)!.form })
          }
        }
      }

      const warnings = ftResult.warnings()
      ftResult.free()
      if (source !== tableau) source.free()
      return {
        data: {
          patternCount,
          constraintCount,
          formInputs,
          patterns,
          winners,
          torder,
          alwaysWinners,
          nonImplicators,
          warnings,
        },
      }
    },
    [tableau, mergeDuplicates],
  )

  const { state: runnerState, run: handleRun } = useChunkedRunner(createRunner, extractResult)

  const result: FtState | null =
    runnerState.status === 'done'
      ? runnerState.result
      : runnerState.status === 'error'
        ? { error: runnerState.error }
        : null
  const isLoading = runnerState.status === 'running'

  const successResult: FtResultData | null = result && !result.error ? (result.data ?? null) : null

  function handleDownload() {
    try {
      const filename = inputFilename || 'tableau.txt'
      const opts = buildOpts()
      let output: string
      try {
        output = format_factorial_typology_output(tableauText, filename, aprioriText, opts)
      } finally {
        opts.free()
      }
      download(output, makeOutputFilename(inputFilename, 'FactorialTypology'))
    } catch (err) {
      console.error('Download error:', err)
      alert('Error generating download: ' + err)
    }
  }

  /** Download one of the tab-delimited side files VB6 writes next to the FT results. */
  function downloadSideFile(
    suffix: string,
    format: (text: string, apriori: string, opts: FtOptions) => string,
  ) {
    const opts = buildOpts()
    try {
      download(format(tableauText, aprioriText, opts), makeOutputFilename(inputFilename, suffix))
    } catch (err) {
      console.error(`${suffix} download error:`, err)
      alert(`Error generating ${suffix} download: ` + err)
    } finally {
      opts.free()
    }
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
