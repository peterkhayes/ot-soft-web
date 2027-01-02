/**
 * The loaded input file (VB6 `gFileName` + `gFileSuffix`) and the names VB6 derives from it.
 */
import type { InputEncoding } from '../types.ts'

export interface InputFile {
  /** File name with suffix, e.g. `TinyIllustrativeFile.txt`. */
  name: string
  text: string
  encoding: InputEncoding
}

/** VB6 `gFileName`: the name without its suffix. */
export function fileStem(name: string): string {
  const dot = name.lastIndexOf('.')
  return dot > 0 ? name.slice(0, dot) : name
}

/** VB6 `gFileSuffix`: the suffix with its dot (`.txt`), or empty. */
export function fileSuffix(name: string): string {
  const dot = name.lastIndexOf('.')
  return dot > 0 ? name.slice(dot) : ''
}

/** The folder VB6 writes a file's outputs to: `FilesFor<name>`. */
export function outputFolderName(name: string): string {
  return `FilesFor${fileStem(name)}`
}

/** How VB6 shows a file in the output folder in messages (it shows the full path). */
export function outputPath(name: string, file: string): string {
  return `${outputFolderName(name)}/${file}`
}

/** VB6 names of the files in `FilesFor<name>`, from the input file name. */
export function outputFileNames(name: string) {
  const stem = fileStem(name)
  return {
    draft: `${stem}DraftOutput.txt`,
    html: `ResultsFor${stem}.htm`,
    howIRanked: `HowIRanked${stem}.txt`,
    stringency: `StringencyRelationsAmongContraintsFor${stem}.txt`,
    sorted: `${stem}Sorted.txt`,
    apriori: `${stem}APriori.txt`,
    hasse: `${stem}Hasse.txt`,
    tOrder: `${stem}TOrder.txt`,
    ftSum: `${stem}FTSum.txt`,
    compactSum: `${stem}CompactSum.txt`,
    history: `${stem}History.txt`,
    fullHistory: `${stem}FullHistory.txt`,
    candidateProbHistory: `${stem}HistoryOfCandidateProbabilities.txt`,
    tabbedOutput: `${stem}TabbedOutput.txt`,
    mostRecentRankingValues: `${stem}MostRecentRankingValues.txt`,
    mostRecentWeights: `${stem}MostRecentWeights.txt`,
    modelParameters: `${stem}ModelParameters.txt`,
    customLearningSchedule: `${stem}CustomLearningSchedule.txt`,
    initialRankings: `${stem}InitialRankings.txt`,
    nhgHistory: `${stem}History.xls`,
    nhgFullHistory: `${stem}FullHistory.xls`,
    historyOfWeights: `${stem}HistoryOfWeights.txt`,
    historyOfOutputProbabilities: `${stem}HistoryOfOutputProbabilities.txt`,
    /** GLA ▸ Multiple runs. VB6 writes it beside the input file, not in `FilesFor<name>`. */
    collateRuns: 'CollateRuns.txt',
  }
}

export type OutputFileNames = ReturnType<typeof outputFileNames>
