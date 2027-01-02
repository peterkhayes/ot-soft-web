/**
 * One-shot engine calls, run inside the worker.
 *
 * Each takes and returns plain data; the main thread reaches them through `src/wasm.ts`, which
 * derives its async signatures from this object's type.
 */
import type {
  FredOptions as FredOptionsClass,
  FtOptions as FtOptionsClass,
  MaxEntOptions as MaxEntOptionsClass,
  NhgOptions as NhgOptionsClass,
} from '../../pkg/ot_soft.js'
import * as wasm from '../../pkg/ot_soft.js'
import type { ClassicalAlgorithm, InputEncoding } from '../types.ts'
import type { ConstraintData, OptionsInit, TableauData } from './types.ts'
import { cachedTableau, parseTableauData, readDefaults, withOptions } from './wasmData.ts'

export type FredOptionsInit = OptionsInit<FredOptionsClass>
export type FtOptionsInit = OptionsInit<FtOptionsClass>
export type MaxEntOptionsInit = OptionsInit<MaxEntOptionsClass>
export type NhgOptionsInit = OptionsInit<NhgOptionsClass>
export type GlaOptionsInit = OptionsInit<wasm.GlaOptions>

/** What the Rust formatters need to know about the input file. */
export interface ClassicalInput {
  algorithm: ClassicalAlgorithm
  text: string
  filename: string
  /** A priori rankings file contents; ignored by BCD, which does not support them. */
  apriori: string
}

export interface ClassicalRunResult {
  success: boolean
  strata: { constraints: ConstraintData[] }[]
  /** Each constraint's 1-based stratum, in tableau order (0 if unranked). */
  constraintStrata: number[]
  warnings: string[]
  /** FRed Hasse diagram (DOT), when requested and it could be drawn. */
  hasseDot?: string
  /** VB6 `HowIRanked.txt`. */
  log: string
}

function isBcd(algorithm: ClassicalAlgorithm): boolean {
  return algorithm === 'bcd' || algorithm === 'bcd-specific'
}

function runClassicalAlgorithm({ algorithm, text, filename, apriori }: ClassicalInput) {
  switch (algorithm) {
    case 'rcd':
      return wasm.run_rcd(text, filename, apriori)
    case 'lfcd':
      return wasm.run_lfcd(text, filename, apriori)
    case 'bcd':
    case 'bcd-specific':
      return wasm.run_bcd(text, algorithm === 'bcd-specific')
    default: {
      const unreachable: never = algorithm
      throw new Error(`Unknown algorithm: ${String(unreachable)}`)
    }
  }
}

export const calls = {
  /** The Rust defaults of every options class. */
  option_defaults: () => ({
    fred: readDefaults(wasm.FredOptions),
    ft: readDefaults(wasm.FtOptions),
    gla: readDefaults(wasm.GlaOptions),
    maxent: readDefaults(wasm.MaxEntOptions),
    nhg: readDefaults(wasm.NhgOptions),
  }),

  decode_input_bytes: (bytes: Uint8Array): { text: string; encoding: InputEncoding } => {
    const decoded = wasm.decode_input_bytes(bytes)
    try {
      return { text: decoded.text, encoding: decoded.encoding as InputEncoding }
    } finally {
      decoded.free()
    }
  },

  encode_output: (text: string, encoding: InputEncoding, html: boolean): Uint8Array =>
    wasm.encode_output(text, encoding, html),

  /** A ZIP archive of text files, each encoded as `encode_output` would download it. */
  zip_text_files: (
    files: { path: string; text: string; html: boolean }[],
    encoding: InputEncoding,
  ): Uint8Array => {
    const zip = new wasm.ZipBuilder()
    try {
      for (const file of files) {
        zip.add_file(file.path, wasm.encode_output(file.text, encoding, file.html))
      }
    } catch (err) {
      zip.free()
      throw err
    }
    return zip.finish()
  },

  parse_tableau: (text: string): TableauData => parseTableauData(text),

  /** VB6's duplicate-violations Yes/No/Cancel question, or null if there are no duplicates. */
  duplicate_violations_prompt: (text: string): string | null =>
    wasm.duplicate_violations_prompt(text) ?? null,

  /** VB6's multiple-winners Yes/No caution before a Classical OT ranking, or null. */
  multiple_winners_prompt: (text: string): string | null =>
    wasm.multiple_winners_prompt(text) ?? null,

  /** Blank `<name>APriori.txt` template. */
  format_apriori_template: (text: string): string => wasm.format_apriori_template(text),

  /** `<name>APriori.txt` from a ranking's 1-based strata, one per constraint. */
  format_apriori_from_strata: (text: string, strata: number[]): string =>
    wasm.format_apriori_from_strata(text, new Uint32Array(strata)),

  /** The tableau with candidates sorted by harmony under the RCD ranking (VB6 default display). */
  sorted_tableau_for_display: (text: string): TableauData =>
    parseTableauData(wasm.format_sorted_tableau_for_display(text)),

  nhg_initial_weights_template: (text: string): string =>
    cachedTableau(text).tableau.nhg_initial_weights_template(),

  gla_model_parameters_template: (text: string, maxentMode: boolean): string =>
    wasm.gla_model_parameters_template(text, maxentMode),

  // ─── Classical OT (RCD / BCD / LFCD) ──────────────────────────────────────

  run_classical: (
    input: ClassicalInput,
    fred: { includeFred: boolean; useMib: boolean },
  ): ClassicalRunResult => {
    const apriori = isBcd(input.algorithm) ? '' : input.apriori
    wasm.clear_log()
    const result = runClassicalAlgorithm({ ...input, apriori })
    try {
      const log = wasm.get_log()
      const { constraints } = cachedTableau(input.text).data
      const strata = Array.from({ length: result.num_strata() }, () => ({
        constraints: [] as ConstraintData[],
      }))
      constraints.forEach((constraint, i) => {
        const stratum = result.get_stratum(i)
        if (stratum !== undefined && stratum >= 1 && stratum <= strata.length) {
          strata[stratum - 1].constraints.push(constraint)
        }
      })
      let hasseDot: string | undefined
      if (fred.includeFred) {
        try {
          hasseDot = wasm.fred_hasse_dot(input.text, apriori, fred.useMib)
        } catch (e) {
          console.warn('Hasse diagram generation failed:', e)
        }
      }
      const constraintStrata = constraints.map((_, i) => result.get_stratum(i) ?? 0)
      return {
        success: result.success(),
        strata,
        constraintStrata,
        warnings: result.warnings(),
        hasseDot,
        log,
      }
    } finally {
      result.free()
    }
  },

  format_classical_output: (input: ClassicalInput, fredInit: FredOptionsInit): string =>
    withOptions(wasm.FredOptions, fredInit, (fredOpts) => {
      const { algorithm, text, filename, apriori } = input
      return isBcd(algorithm)
        ? wasm.format_bcd_output(text, filename, algorithm === 'bcd-specific', fredOpts)
        : algorithm === 'lfcd'
          ? wasm.format_lfcd_output(text, filename, apriori, fredOpts)
          : wasm.format_rcd_output(text, filename, apriori, fredOpts)
    }),

  format_classical_html_output: (input: ClassicalInput, fredInit: FredOptionsInit): string =>
    withOptions(wasm.FredOptions, fredInit, (fredOpts) => {
      const { algorithm, text, filename, apriori } = input
      return isBcd(algorithm)
        ? wasm.format_bcd_html_output(text, filename, algorithm === 'bcd-specific', fredOpts)
        : algorithm === 'lfcd'
          ? wasm.format_lfcd_html_output(text, filename, apriori, fredOpts)
          : wasm.format_rcd_html_output(text, filename, apriori, fredOpts)
    }),

  format_sorted_input_file: (
    input: ClassicalInput,
    sortByHarmony: boolean,
    fredInit: FredOptionsInit,
  ): string =>
    withOptions(wasm.FredOptions, fredInit, (fredOpts) =>
      wasm.format_sorted_input_file(
        input.text,
        isBcd(input.algorithm) ? '' : input.apriori,
        input.algorithm,
        sortByHarmony,
        fredOpts,
      ),
    ),

  format_stringency_relations_output: (text: string): string =>
    wasm.format_stringency_relations_output(text),

  // ─── MaxEnt ───────────────────────────────────────────────────────────────

  format_maxent_output: (text: string, filename: string, init: MaxEntOptionsInit): string =>
    withOptions(wasm.MaxEntOptions, init, (opts) =>
      wasm.format_maxent_output(text, filename, opts),
    ),

  // ─── Factorial typology ───────────────────────────────────────────────────

  format_factorial_typology_output: (
    text: string,
    filename: string,
    apriori: string,
    init: FtOptionsInit,
  ): string =>
    withOptions(wasm.FtOptions, init, (opts) =>
      wasm.format_factorial_typology_output(text, filename, apriori, opts),
    ),

  format_torder_file: (text: string, apriori: string, init: FtOptionsInit): string =>
    withOptions(wasm.FtOptions, init, (opts) => wasm.format_torder_file(text, apriori, opts)),

  format_ft_sum: (text: string, apriori: string, init: FtOptionsInit): string =>
    withOptions(wasm.FtOptions, init, (opts) => wasm.format_ft_sum(text, apriori, opts)),

  format_compact_sum_output: (text: string, apriori: string, init: FtOptionsInit): string =>
    withOptions(wasm.FtOptions, init, (opts) =>
      wasm.format_compact_sum_output(text, apriori, opts),
    ),

  /** Deliberately panics inside Rust; for tests of the recovery path only. */
  debug_panic: (): void => wasm.debug_panic(),
}

export type Calls = typeof calls
