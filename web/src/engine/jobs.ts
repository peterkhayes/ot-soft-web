/**
 * Long-running engine jobs, run inside the worker.
 *
 * Each job wraps a Rust `ChunkedRunner`: the worker steps it in time slices, reporting
 * progress and staying responsive to cancellation and other calls between slices. When the
 * runner finishes, `extract` copies its result into plain data for the main thread.
 */
import * as wasm from '../../pkg/ot_soft.js'
import { DuplicateHandling } from '../../pkg/ot_soft.js'
import type { FtResultData, FtTOrderEntry, FtWinnersRow } from '../components/ft/types.ts'
import type { GlaResultState } from '../components/gla/types.ts'
import type { MaxEntResultState } from '../components/maxent/types.ts'
import type { NhgResultState } from '../components/nhg/types.ts'
import { DEFAULT_INPUT_FILENAME } from '../constants.ts'
import type { FtOptionsInit, GlaOptionsInit, MaxEntOptionsInit, NhgOptionsInit } from './calls.ts'
import type { FormData } from './types.ts'
import { cachedTableau, toTableauData, withOptions } from './wasmData.ts'

/** Mirrors the Rust `ChunkedRunner` trait (`rust/src/learning/runner.rs`). */
export interface ChunkedRunner {
  /** Throws an `OtError` when the run reaches a VB6 crash path. */
  run_chunk(maxWork: number): boolean
  progress(): Float64Array
  free(): void
}

export interface JobDefinition<Args extends unknown[], Runner extends ChunkedRunner, Result> {
  /** Work units passed to each `run_chunk` call. */
  chunkSize: number
  create(...args: Args): Runner
  /** Copy the finished runner's result into plain data. The worker frees the runner. */
  extract(runner: Runner, ...args: Args): Result
}

function defineJob<Args extends unknown[], Runner extends ChunkedRunner, Result>(
  definition: JobDefinition<Args, Runner, Result>,
): JobDefinition<Args, Runner, Result> {
  return definition
}

/** Observed percentage of each candidate in a form. */
function observedPercents(form: FormData): number[] {
  const total = form.candidates.reduce((sum, c) => sum + c.frequency, 0)
  return form.candidates.map((c) => (total > 0 ? (c.frequency / total) * 100 : 0))
}

/** The forms a result's candidate indices refer to: those of `merge()` if duplicates were merged. */
function formsAfterMerging(
  forms: FormData[],
  handling: DuplicateHandling | undefined,
  merge: () => wasm.Tableau,
): FormData[] {
  if (handling !== DuplicateHandling.Merge) return forms
  const merged = merge()
  try {
    return toTableauData(merged).forms
  } finally {
    merged.free()
  }
}

export interface GlaJobResult extends GlaResultState {
  /** VB6 `MostRecentRankingValues.txt`, offered as initial values for the next run. */
  mostRecentRankingValues: string
}

export const jobs = {
  maxent: defineJob({
    chunkSize: 50_000,
    create: (text: string, init: MaxEntOptionsInit) =>
      withOptions(wasm.MaxEntOptions, init, (opts) => new wasm.MaxEntRunner(text, opts)),
    extract: (runner, text, init): MaxEntResultState => {
      const r = runner.take_result()
      try {
        const { constraints, forms } = cachedTableau(text).data
        const weights = constraints.map((c, i) => ({ ...c, weight: r.get_weight(i) }))
        if (init.sort_by_weight) weights.sort((a, b) => b.weight - a.weight)
        return {
          weights,
          forms: forms.map((form, fi) => {
            const obsPcts = observedPercents(form)
            return {
              input: form.input,
              candidates: form.candidates.map((cand, ci) => ({
                form: cand.form,
                obsPct: obsPcts[ci],
                predPct: r.get_predicted_prob(fi, ci) * 100,
                violations: cand.violations,
              })),
            }
          }),
          logProb: r.log_prob(),
          warnings: r.warnings(),
          history: r.history() ?? undefined,
          outputProbHistory: r.output_prob_history() ?? undefined,
        }
      } finally {
        r.free()
      }
    },
  }),

  nhg: defineJob({
    chunkSize: 50_000,
    create: (text: string, init: NhgOptionsInit) =>
      withOptions(wasm.NhgOptions, init, (opts) => new wasm.NhgRunner(text, opts)),
    extract: (runner, text, init): NhgResultState => {
      const r = runner.take_result()
      const filename = init.input_file_name ?? DEFAULT_INPUT_FILENAME
      try {
        const { tableau, data } = cachedTableau(text)
        return {
          weights: data.constraints.map((c, i) => ({ ...c, weight: r.get_weight(i) })),
          forms: data.forms.map((form, fi) => {
            const obsPcts = observedPercents(form)
            return {
              input: form.input,
              totalFreq: form.candidates.reduce((sum, c) => sum + c.frequency, 0),
              candidates: form.candidates.map((cand, ci) => ({
                form: cand.form,
                frequency: cand.frequency,
                obsPct: obsPcts[ci],
                genCount: r.get_test_count(fi, ci),
                genPct: r.get_test_prob(fi, ci) * 100,
              })),
            }
          }),
          logLikelihood: r.log_likelihood(),
          zeroPredictionWarning: r.zero_prediction_warning(),
          warnings: r.warnings(),
          history: r.history() ?? undefined,
          fullHistory: r.full_history() ?? undefined,
          formattedOutput: r.format_output(tableau, filename),
          tabbedOutput: r.tabbed_output(tableau),
          mostRecentWeights: r.most_recent_weights(tableau),
        }
      } finally {
        r.free()
      }
    },
  }),

  gla: defineJob({
    chunkSize: 50_000,
    create: (text: string, init: GlaOptionsInit) =>
      withOptions(wasm.GlaOptions, init, (opts) => new wasm.GlaRunner(text, opts)),
    extract: (runner, text, init): GlaJobResult => {
      const r = runner.take_result()
      const filename = init.input_file_name ?? DEFAULT_INPUT_FILENAME
      try {
        const { tableau, data } = cachedTableau(text)
        const values = data.constraints.map((c, i) => ({
          ...c,
          value: r.get_ranking_value(i),
          active: r.get_active_constraint(i),
        }))
        const forms = formsAfterMerging(data.forms, init.duplicates, () =>
          r.effective_tableau(tableau),
        )
        const maxentMode = r.is_maxent_mode()

        let hasseDot: string | undefined
        let pairwiseData: GlaResultState['pairwiseData']
        if (!maxentMode) {
          const rankingValues = new Float64Array(values.map((v) => v.value))
          try {
            hasseDot = wasm.gla_hasse_dot(text, rankingValues)
          } catch (e) {
            console.warn('GLA Hasse diagram generation failed:', e)
          }
          try {
            pairwiseData = JSON.parse(
              wasm.gla_pairwise_probabilities_json(text, rankingValues),
            ) as GlaResultState['pairwiseData']
          } catch (e) {
            console.warn('GLA pairwise probabilities data generation failed:', e)
          }
        }

        return {
          values,
          forms: forms.map((form, fi) => {
            const obsPcts = observedPercents(form)
            return {
              input: form.input,
              candidates: form.candidates.map((cand, ci) => ({
                form: cand.form,
                obsPct: obsPcts[ci],
                genPct: r.get_test_prob(fi, ci) * 100,
              })),
            }
          }),
          logLikelihood: r.log_likelihood(),
          maxentMode,
          warnings: r.warnings(),
          likelihoodCaution: r.likelihood_caution() ?? undefined,
          hasseDot,
          pairwiseData,
          history: r.history() ?? undefined,
          fullHistory: r.full_history() ?? undefined,
          candidateProbHistory: r.candidate_prob_history() ?? undefined,
          formattedOutput: r.format_output(tableau, filename),
          tabbedOutput: r.tabbed_output(tableau),
          mostRecentRankingValues: r.most_recent_ranking_values(tableau),
        }
      } finally {
        r.free()
      }
    },
  }),

  /** GLA run `runCount` times; the result is the `CollateRuns.txt` content. */
  glaMultipleRuns: defineJob({
    chunkSize: 1,
    create: (text: string, runCount: number, init: GlaOptionsInit) =>
      withOptions(
        wasm.GlaOptions,
        init,
        (opts) => new wasm.GlaMultipleRunsRunner(text, runCount, opts),
      ),
    extract: (runner): string => runner.take_result(),
  }),

  factorialTypology: defineJob({
    chunkSize: 50_000,
    create: (text: string, filename: string, apriori: string, init: FtOptionsInit) =>
      withOptions(wasm.FtOptions, init, (opts) => new wasm.FtRunner(text, filename, apriori, opts)),
    extract: (runner, text, _filename, _apriori, init): FtResultData => {
      const r = runner.take_result()
      try {
        // With merged duplicates the result's candidate indices refer to the merged tableau.
        const { tableau, data } = cachedTableau(text)
        const forms = formsAfterMerging(data.forms, init.duplicates, () =>
          tableau.with_duplicates_handled(DuplicateHandling.Merge),
        )

        const patternCount = r.pattern_count()
        const patterns = Array.from({ length: patternCount }, (_, pi) => {
          const cands = forms.map(
            (form, fi) => form.candidates[r.get_pattern_candidate(pi, fi) ?? 0],
          )
          return {
            candidates: cands.map((c) => c.form),
            isWinner: cands.map((c) => c.frequency > 0),
          }
        })

        const winners: FtWinnersRow[] = forms.map((form, fi) => ({
          formInput: form.input,
          candidates: form.candidates.map((cand, ci) => ({
            form: cand.form,
            isWinner: cand.frequency > 0,
            derivable: r.is_candidate_derivable(fi, ci),
          })),
        }))

        const torderPairs = Array.from({ length: r.torder_count() }, (_, i) => ({
          implicator: [r.get_torder_implicator_form(i), r.get_torder_implicator_candidate(i)],
          implicated: [r.get_torder_implicated_form(i), r.get_torder_implicated_candidate(i)],
        }))
        const torder: FtTOrderEntry[] = torderPairs.map(({ implicator, implicated }) => ({
          implicatorInput: forms[implicator[0]].input,
          implicatorCandidate: forms[implicator[0]].candidates[implicator[1]].form,
          implicatedInput: forms[implicated[0]].input,
          implicatedCandidate: forms[implicated[0]].candidates[implicated[1]].form,
        }))

        const alwaysWinners = winners.flatMap((row) => {
          const derivable = row.candidates.filter((c) => c.derivable)
          return derivable.length === 1
            ? [{ input: row.formInput, candidate: derivable[0].form }]
            : []
        })

        const implicatorKeys = new Set(torderPairs.map(({ implicator }) => implicator.join(':')))
        const nonImplicators = forms.flatMap((form, fi) =>
          form.candidates
            .filter((_, ci) => !implicatorKeys.has(`${fi}:${ci}`))
            .map((cand) => ({ input: form.input, candidate: cand.form })),
        )

        return {
          patternCount,
          constraintCount: data.constraints.length,
          formInputs: forms.map((f) => f.input),
          patterns,
          winners,
          torder,
          alwaysWinners,
          nonImplicators,
          warnings: r.warnings(),
        }
      } finally {
        r.free()
      }
    },
  }),
}

export type Jobs = typeof jobs
