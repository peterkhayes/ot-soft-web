import type { ResultState } from '../../types.ts'
import type { NhgDefaults } from '../../wasmDefaults.ts'

export interface NhgResultState {
  weights: { fullName: string; abbrev: string; weight: number }[]
  forms: {
    input: string
    totalFreq: number
    candidates: {
      form: string
      frequency: number
      obsPct: number
      genCount: number
      genPct: number
    }[]
  }[]
  logLikelihood: number
  zeroPredictionWarning: boolean
  /** VB6 MsgBox cautions the run carried on past, formatted by Rust. */
  warnings: string[]
  history?: string
  fullHistory?: string
  /** Download text for this exact run, formatted by Rust from the stored result. */
  formattedOutput: string
  /** VB6 `TabbedOutput.txt` for this run. */
  tabbedOutput: string
  /** VB6 `MostRecentWeights.txt`; also the text for "weights from the previous run". */
  mostRecentWeights: string
}

export type NhgState = ResultState<NhgResultState>

export type NhgParams = NhgDefaults

export type SetNhgParams = (update: Partial<NhgParams>) => void
