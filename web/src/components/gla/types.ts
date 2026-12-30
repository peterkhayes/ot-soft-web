import type { ResultState } from '../../types.ts'
import type { GlaDefaults } from '../../wasmDefaults.ts'

export interface GlaResultState {
  values: { fullName: string; abbrev: string; value: number; active: boolean }[]
  forms: {
    input: string
    candidates: { form: string; obsPct: number; genPct: number }[]
  }[]
  logLikelihood: number
  maxentMode: boolean
  /** VB6 MsgBox-and-continue notices from Rust (not errors). */
  warnings: string[]
  /** The report's log-likelihood caution line, from Rust. */
  likelihoodCaution?: string
  hasseDot?: string
  pairwiseData?: { headers: string[]; matrix: string[][] }
  history?: string
  fullHistory?: string
  candidateProbHistory?: string
  /** Download text for this exact run, formatted by Rust from the stored result. */
  formattedOutput: string
  /** VB6 `TabbedOutput.txt` for this run. */
  tabbedOutput: string
}

export type GlaState = ResultState<GlaResultState>

export type GlaParams = GlaDefaults

export type SetGlaParams = (update: Partial<GlaParams>) => void
