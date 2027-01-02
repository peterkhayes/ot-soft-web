/**
 * The main window's choices (VB6 `Form1` controls and checkable menu items), with their VB6
 * defaults. Persisted in the browser like VB6's `OTSoftRememberUserChoices.txt`.
 */
import type { ClassicalAlgorithm } from '../../types.ts'
import { AxisMode } from '../../wasm.ts'
import { rcdDefaults } from '../../wasmDefaults.ts'

/** The "Choose framework" option buttons. */
export type Framework = 'classical' | 'maxent' | 'nhg' | 'stochastic'

/** What View Results does (VB6 `EditorChoice`, set from the View menu). */
export type ViewChoice = 'internal' | 'wordProcessor' | 'webPage'

export interface MainSettings {
  framework: Framework
  // Ranking argumentation frame, and Diagnostics
  includeFred: boolean
  useMib: boolean
  showDetails: boolean
  includeMiniTableaux: boolean
  diagnostics: boolean
  // Options for crowded tableaux
  axisMode: AxisMode
  // View menu
  viewChoice: ViewChoice
  // Factorial Typology menu
  ftIncludeRankings: boolean
  ftIncludeTableaux: boolean
  ftSumFile: boolean
  ftCompactFile: boolean
  // A Priori Rankings menu
  constrainByApriori: boolean
  // Options menu
  saveSortedCopy: boolean
  lowFaithfulness: boolean
  biasedConstraintDemotion: boolean
  /** Hidden in VB6 (`mnuSpecificBCD.Visible = False`); kept for the Rust option. */
  specificBcd: boolean
  sortByHarmony: boolean
}

export const SETTINGS_STORAGE_KEY = 'otsoft:main-settings'

/** VB6 startup defaults (`Main.frm` properties and the shipped settings file). */
export function mainDefaults(): MainSettings {
  const fred = rcdDefaults()
  return {
    framework: 'maxent',
    includeFred: fred.includeFred,
    useMib: fred.useMib,
    // Main.frm checks these two; the Rust defaults leave them off for shorter reports.
    showDetails: true,
    includeMiniTableaux: fred.includeMiniTableaux,
    diagnostics: true,
    axisMode: AxisMode.SwitchAll,
    viewChoice: 'internal',
    ftIncludeRankings: false,
    ftIncludeTableaux: false,
    ftSumFile: false,
    ftCompactFile: false,
    constrainByApriori: false,
    saveSortedCopy: false,
    lowFaithfulness: false,
    biasedConstraintDemotion: false,
    specificBcd: false,
    sortByHarmony: true,
  }
}

/** VB6 `RecordAlgorithmChoice`: the Classical OT variant the Options menu selects. */
export function classicalAlgorithm(s: MainSettings): ClassicalAlgorithm {
  if (s.lowFaithfulness) return 'lfcd'
  if (s.biasedConstraintDemotion) return s.specificBcd ? 'bcd-specific' : 'bcd'
  return 'rcd'
}

/** The Rank button's caption after choosing a framework (`Main.frm:1861-1872`). */
export function rankCaptionFor(framework: Framework, fileName: string): string {
  switch (framework) {
    case 'classical':
      return `Rank constraints for ${fileName}`
    case 'stochastic':
      return `Compute ranking values for ${fileName}`
    case 'maxent':
    case 'nhg':
      return `Compute weights for ${fileName}`
    default: {
      const unreachable: never = framework
      return unreachable
    }
  }
}
