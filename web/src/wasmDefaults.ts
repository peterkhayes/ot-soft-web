/**
 * Panel defaults built from the Rust option defaults (`wasmOptionDefaults`), so the web
 * frontend always stays in sync with Rust — no duplicated values.
 *
 * IMPORTANT: These getters must only be called after `initWasm()` has resolved
 * (i.e. inside component bodies that render after WASM loads).
 */

import type { ClassicalAlgorithm } from './types.ts'
import { DuplicateHandling, wasmOptionDefaults } from './wasm.ts'

/** The defaults read from Rust include every readable field. */
function required<T>(defaults: T): Required<T> {
  return defaults as Required<T>
}

// ─── GLA ─────────────────────────────────────────────────────────────────────

/**
 * The Rust GLA defaults the VB6 `GLA` window starts from. The numeric text boxes start from the
 * remembered settings instead (`forms/gla/settings.ts`), as in VB6.
 */
export interface GlaDefaults {
  /** The a priori text box's `.frm` text (20). */
  aprioriGap: number
  includeTableaux: boolean
  exactProportions: boolean
  magriUpdateRule: boolean
}

let _gla: GlaDefaults | null = null
export function glaDefaults(): GlaDefaults {
  if (!_gla) {
    const d = required(wasmOptionDefaults().gla)
    _gla = {
      aprioriGap: d.apriori_gap,
      includeTableaux: d.include_tableaux,
      exactProportions: d.exact_proportions,
      magriUpdateRule: d.magri_update_rule,
    }
  }
  return _gla
}

// ─── NHG ─────────────────────────────────────────────────────────────────────

/**
 * The Rust NHG defaults the VB6 `NoisyHarmonicGrammar` window's remembered check boxes and
 * menu items start from (`forms/nhg/settings.ts`). The shared schedule text boxes start from
 * the GLA settings, as in VB6.
 */
export interface NhgDefaults {
  noiseByCell: boolean
  postMultNoise: boolean
  noiseForZeroCells: boolean
  lateNoise: boolean
  exponentialNhg: boolean
  negativeWeightsOk: boolean
  resolveTiesBySkipping: boolean
}

let _nhg: NhgDefaults | null = null
export function nhgDefaults(): NhgDefaults {
  if (!_nhg) {
    const d = required(wasmOptionDefaults().nhg)
    _nhg = {
      noiseByCell: d.noise_by_cell,
      postMultNoise: d.post_mult_noise,
      noiseForZeroCells: d.noise_for_zero_cells,
      lateNoise: d.late_noise,
      exponentialNhg: d.exponential_nhg,
      negativeWeightsOk: d.negative_weights_ok,
      resolveTiesBySkipping: d.resolve_ties_by_skipping,
    }
  }
  return _nhg
}

// ─── RCD (FredOptions) ───────────────────────────────────────────────────────

export interface RcdDefaults {
  // UI-only (no Rust equivalent)
  algorithm: ClassicalAlgorithm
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
    const d = required(wasmOptionDefaults().fred)
    _rcd = {
      algorithm: 'rcd',
      includeFred: d.include_fred,
      useMib: d.use_mib,
      showDetails: d.show_details,
      includeMiniTableaux: d.include_mini_tableaux,
      diagnostics: d.diagnostics,
    }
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
    const d = required(wasmOptionDefaults().ft)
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
  }
  return _ft
}
