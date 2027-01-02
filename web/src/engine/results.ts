/**
 * Plain-data results of the engine jobs (`jobs.ts`), as the learner windows receive them.
 */

export interface FtCandidate {
  form: string
  isWinner: boolean
  derivable: boolean
}

export interface FtWinnersRow {
  formInput: string
  candidates: FtCandidate[]
}

export interface FtTOrderEntry {
  implicatorInput: string
  implicatorCandidate: string
  implicatedInput: string
  implicatedCandidate: string
}

export interface FtResultData {
  patternCount: number
  constraintCount: number
  formInputs: string[]
  patterns: { candidates: string[]; isWinner: boolean[] }[]
  winners: FtWinnersRow[]
  torder: FtTOrderEntry[]
  alwaysWinners: { input: string; candidate: string }[]
  nonImplicators: { input: string; candidate: string }[]
  warnings: string[]
}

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

export interface MaxEntResultState {
  weights: { abbrev: string; fullName: string; weight: number }[]
  forms: {
    input: string
    candidates: {
      form: string
      obsPct: number
      predPct: number
      violations: number[]
    }[]
  }[]
  logProb: number
  warnings: string[]
  history?: string
  outputProbHistory?: string
}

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
