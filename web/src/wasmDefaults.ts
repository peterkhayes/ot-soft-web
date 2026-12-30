/**
 * Lazy-cached defaults read from Rust/WASM option constructors.
 *
 * Each getter constructs a WASM options object once, reads its default field
 * values, frees the WASM object, and caches the result. This ensures the web
 * frontend always stays in sync with the Rust defaults — no duplicated values.
 *
 * IMPORTANT: These getters must only be called after WASM is initialized
 * (i.e. inside component bodies that render after WASM loads).
 */

import { DEFAULT_SCHEDULE_TEMPLATE } from './constants.ts'
import {
  DuplicateHandling,
  FredOptions,
  FtOptions,
  GlaOptions,
  InitialRankings,
  MaxEntOptions,
  NhgOptions,
} from './wasm.ts'

// ─── MaxEnt ──────────────────────────────────────────────────────────────────

export interface MaxEntDefaults {
  iterations: number
  weightMin: number
  weightMax: number
  usePrior: boolean
  sigmaSquared: number
  generateHistory: boolean
  generateOutputProbHistory: boolean
  sortByWeight: boolean
  /** Contents of the VB6 decimal-places text box (Rust interprets it with `Val`). */
  decimalPlaces: string
}

let _maxent: MaxEntDefaults | null = null
export function maxentDefaults(): MaxEntDefaults {
  if (!_maxent) {
    const d = new MaxEntOptions()
    _maxent = {
      iterations: d.iterations,
      weightMin: d.weight_min,
      weightMax: d.weight_max,
      usePrior: d.use_prior,
      sigmaSquared: d.sigma_squared,
      generateHistory: d.generate_history,
      generateOutputProbHistory: d.generate_output_prob_history,
      sortByWeight: d.sort_by_weight,
      decimalPlaces: String(d.decimal_places),
    }
    d.free()
  }
  return _maxent
}

// ─── GLA ─────────────────────────────────────────────────────────────────────

export interface GlaDefaults {
  maxentMode: boolean
  cycles: number
  initialPlasticity: number
  finalPlasticity: number
  testTrials: number
  negativeWeightsOk: boolean
  gaussianPrior: boolean
  initialRankings: InitialRankings
  customRankMark: number
  customRankFaith: number
  magriUpdateRule: boolean
  exactProportions: boolean
  aprioriText: string
  aprioriGap: number
  generateHistory: boolean
  generateFullHistory: boolean
  generateCandidateProbHistory: boolean
  includeTableaux: boolean
  // UI-only (no Rust equivalent)
  showApriori: boolean
  /** Contents of ModelParameters.txt (fully customized initial values, Gaussian prior). */
  initialRankingsText: string
  useCustomSchedule: boolean
  customSchedule: string
  multipleRunsCount: number
}

let _gla: GlaDefaults | null = null
export function glaDefaults(): GlaDefaults {
  if (!_gla) {
    const d = new GlaOptions()
    _gla = {
      maxentMode: d.maxent_mode,
      cycles: d.cycles,
      initialPlasticity: d.initial_plasticity,
      finalPlasticity: d.final_plasticity,
      testTrials: d.test_trials,
      negativeWeightsOk: d.negative_weights_ok,
      gaussianPrior: d.gaussian_prior,
      initialRankings: d.initial_rankings,
      customRankMark: d.custom_rank_mark,
      customRankFaith: d.custom_rank_faith,
      magriUpdateRule: d.magri_update_rule,
      exactProportions: d.exact_proportions,
      aprioriText: d.apriori_text,
      aprioriGap: d.apriori_gap,
      generateHistory: d.generate_history,
      generateFullHistory: d.generate_full_history,
      generateCandidateProbHistory: d.generate_candidate_prob_history,
      includeTableaux: d.include_tableaux,
      initialRankingsText: '',
      showApriori: false,
      useCustomSchedule: false,
      customSchedule: DEFAULT_SCHEDULE_TEMPLATE,
      multipleRunsCount: 10,
    }
    d.free()
  }
  return _gla
}

// ─── NHG ─────────────────────────────────────────────────────────────────────

export interface NhgDefaults {
  cycles: number
  initialPlasticity: number
  finalPlasticity: number
  testTrials: number
  noiseByCell: boolean
  postMultNoise: boolean
  noiseForZeroCells: boolean
  lateNoise: boolean
  exponentialNhg: boolean
  demiGaussians: boolean
  negativeWeightsOk: boolean
  resolveTiesBySkipping: boolean
  exactProportions: boolean
  generateHistory: boolean
  generateFullHistory: boolean
  includeTableaux: boolean
  initialWeightsMode: InitialRankings
  initialWeightMark: number
  initialWeightFaith: number
  aprioriText: string
  aprioriGap: number
  // UI-only (no Rust equivalent)
  showApriori: boolean
  initialWeightsText: string
  useCustomSchedule: boolean
  customSchedule: string
}

let _nhg: NhgDefaults | null = null
export function nhgDefaults(): NhgDefaults {
  if (!_nhg) {
    const d = new NhgOptions()
    _nhg = {
      cycles: d.cycles,
      initialPlasticity: d.initial_plasticity,
      finalPlasticity: d.final_plasticity,
      testTrials: d.test_trials,
      noiseByCell: d.noise_by_cell,
      postMultNoise: d.post_mult_noise,
      noiseForZeroCells: d.noise_for_zero_cells,
      lateNoise: d.late_noise,
      exponentialNhg: d.exponential_nhg,
      demiGaussians: d.demi_gaussians,
      negativeWeightsOk: d.negative_weights_ok,
      resolveTiesBySkipping: d.resolve_ties_by_skipping,
      exactProportions: d.exact_proportions,
      generateHistory: d.generate_history,
      generateFullHistory: d.generate_full_history,
      includeTableaux: d.include_tableaux,
      initialWeightsMode: d.initial_weights_mode,
      initialWeightMark: d.initial_weight_mark,
      initialWeightFaith: d.initial_weight_faith,
      aprioriText: d.apriori_text,
      aprioriGap: d.apriori_gap,
      showApriori: false,
      initialWeightsText: '',
      useCustomSchedule: false,
      customSchedule: DEFAULT_SCHEDULE_TEMPLATE,
    }
    d.free()
  }
  return _nhg
}

// ─── RCD (FredOptions) ───────────────────────────────────────────────────────

export interface RcdDefaults {
  // UI-only (no Rust equivalent)
  algorithm: 'rcd' | 'bcd' | 'bcd-specific' | 'lfcd'
  // From Rust FredOptions
  includeFred: boolean
  useMib: boolean
  showDetails: boolean
  includeMiniTableaux: boolean
  diagnostics: boolean
}

let _rcd: RcdDefaults | null = null
export function rcdDefaults(): RcdDefaults {
  if (!_rcd) {
    const d = new FredOptions()
    _rcd = {
      algorithm: 'rcd',
      includeFred: d.include_fred,
      useMib: d.use_mib,
      showDetails: d.show_details,
      includeMiniTableaux: d.include_mini_tableaux,
      diagnostics: d.diagnostics,
    }
    d.free()
  }
  return _rcd
}

// ─── Factorial Typology ──────────────────────────────────────────────────────

export interface FtDefaults {
  includeFullListing: boolean
  includeTableaux: boolean
  mergeDuplicates: boolean
  includeFred: boolean
  useMib: boolean
  showDetails: boolean
  includeMiniTableaux: boolean
  // UI-only (no Rust equivalent)
  includeFtsum: boolean
  includeCompactSum: boolean
}

let _ft: FtDefaults | null = null
export function ftDefaults(): FtDefaults {
  if (!_ft) {
    const d = new FtOptions()
    _ft = {
      includeFullListing: d.include_full_listing,
      includeTableaux: d.include_tableaux,
      mergeDuplicates: d.duplicates === DuplicateHandling.Merge,
      includeFred: d.include_fred,
      useMib: d.use_mib,
      showDetails: d.show_details,
      includeMiniTableaux: d.include_mini_tableaux,
      includeFtsum: false,
      includeCompactSum: false,
    }
    d.free()
  }
  return _ft
}
