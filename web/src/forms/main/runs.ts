/**
 * The main window's two runs (VB6 `Rank` for Classical OT, and `cmdFacType_Click`), as plain
 * async functions: ask VB6's questions, run in the engine, and write the `FilesFor<name>` files.
 */
import type { InputFile } from '../../session/inputFile.ts'
import { outputFileNames } from '../../session/inputFile.ts'
import type { OutputFile, OutputFiles } from '../../session/outputFiles.tsx'
import type { MsgBoxFn } from '../../ui/msgBox.tsx'
import {
  type ClassicalInput,
  duplicate_violations_prompt,
  DuplicateHandling,
  format_apriori_from_strata,
  format_classical_html_output,
  format_classical_output,
  format_compact_sum_output,
  format_factorial_typology_output,
  format_ft_sum,
  format_sorted_input_file,
  format_stringency_relations_output,
  format_torder_file,
  type FredOptionsInit,
  type FtOptionsInit,
  multiple_winners_prompt,
  run_classical,
  startJob,
} from '../../wasm.ts'
import { DUPLICATES_TITLE } from './messages.ts'
import { classicalAlgorithm, type MainSettings } from './settings.ts'

export interface RunContext {
  input: InputFile
  settings: MainSettings
  outputs: OutputFiles
  msgBox: MsgBoxFn
}

/** Show a run's VB6 MsgBox-and-continue warnings in turn, skipping those already asked. */
export async function showWarnings(msgBox: MsgBoxFn, warnings: string[], asked: (string | null)[]) {
  for (const warning of warnings) {
    if (!asked.includes(warning)) await msgBox(warning, { icon: 'exclamation' })
  }
}

/**
 * VB6's duplicate-violations question (FT and GLA). Resolves to the handling chosen, or null
 * if the user cancelled (VB6 exits OTSoft; here the run is abandoned).
 */
export async function askDuplicateHandling(
  msgBox: MsgBoxFn,
  text: string,
): Promise<{ handling: DuplicateHandling; prompt: string | null } | null> {
  const prompt = await duplicate_violations_prompt(text)
  if (!prompt) return { handling: DuplicateHandling.Ignore, prompt }
  const answer = await msgBox(prompt, {
    buttons: 'yesNoCancel',
    icon: 'exclamation',
    title: DUPLICATES_TITLE,
  })
  if (answer === 'cancel') return null
  return {
    handling: answer === 'yes' ? DuplicateHandling.Merge : DuplicateHandling.Ignore,
    prompt,
  }
}

function fredOptions(settings: MainSettings): FredOptionsInit {
  return {
    include_fred: settings.includeFred,
    use_mib: settings.useMib,
    show_details: settings.showDetails,
    include_mini_tableaux: settings.includeMiniTableaux,
    diagnostics: settings.diagnostics,
    axis_mode: settings.axisMode,
    sort_candidates_by_harmony: settings.sortByHarmony,
  }
}

/** The a priori rankings file, if the A Priori menu's main item is checked. */
function aprioriInEffect({ input, settings, outputs }: RunContext): string {
  if (!settings.constrainByApriori) return ''
  return outputs.get(outputFileNames(input.name).apriori)?.text ?? ''
}

/**
 * Classical OT ranking (VB6 `Rank`, `Main.frm:5135`). Returns false if the user stopped it.
 * `saveStrataAsApriori`: A Priori ▸ "Use strata obtained in ranking…" was chosen this session.
 */
export async function rankClassical(
  ctx: RunContext,
  saveStrataAsApriori: boolean,
): Promise<boolean> {
  const { input, settings, outputs, msgBox } = ctx
  const names = outputFileNames(input.name)

  const caution = await multiple_winners_prompt(input.text)
  if (caution && (await msgBox(caution, { buttons: 'yesNo', icon: 'exclamation' })) !== 'yes') {
    return false
  }

  const classicalInput: ClassicalInput = {
    algorithm: classicalAlgorithm(settings),
    text: input.text,
    filename: input.name,
    apriori: aprioriInEffect(ctx),
  }
  const fred = fredOptions(settings)
  const result = await run_classical(classicalInput, {
    includeFred: settings.includeFred,
    useMib: settings.useMib,
  })

  const [draft, html, stringency, sorted, strataApriori] = await Promise.all([
    format_classical_output(classicalInput, fred),
    format_classical_html_output(classicalInput, fred),
    format_stringency_relations_output(input.text),
    result.success && settings.saveSortedCopy
      ? format_sorted_input_file(classicalInput, settings.sortByHarmony, fred)
      : null,
    result.success && saveStrataAsApriori
      ? format_apriori_from_strata(input.text, result.constraintStrata)
      : null,
  ])

  const files: OutputFile[] = [
    { name: names.draft, text: draft },
    { name: names.html, text: html, html: true },
    { name: names.howIRanked, text: result.log },
    { name: names.stringency, text: stringency },
  ]
  if (sorted !== null) files.push({ name: names.sorted, text: sorted })
  if (strataApriori !== null)
    files.push({ name: names.apriori, text: strataApriori, persist: true })
  if (result.success && result.hasseDot) files.push({ name: names.hasse, text: result.hasseDot })
  outputs.write(files)

  await showWarnings(msgBox, result.warnings, [caution])
  return true
}

/** Factorial typology (VB6 `cmdFacType_Click`, `Main.frm:1921`). Returns false if cancelled. */
export async function runFactorialTypology(
  ctx: RunContext,
  onProgress: (completed: number, total: number) => void,
): Promise<boolean> {
  const { input, settings, outputs, msgBox } = ctx
  const names = outputFileNames(input.name)

  const duplicates = await askDuplicateHandling(msgBox, input.text)
  if (!duplicates) return false

  const apriori = aprioriInEffect(ctx)
  const opts: FtOptionsInit = {
    include_full_listing: settings.ftIncludeRankings,
    include_tableaux: settings.ftIncludeTableaux,
    duplicates: duplicates.handling,
    include_fred: settings.includeFred,
    use_mib: settings.useMib,
    show_details: settings.showDetails,
    include_mini_tableaux: settings.includeMiniTableaux,
    axis_mode: settings.axisMode,
    sort_candidates_by_harmony: settings.sortByHarmony,
  }

  const result = await startJob(
    'factorialTypology',
    [input.text, input.name, apriori, opts],
    onProgress,
  ).result

  const [draft, tOrder, ftSum, compactSum] = await Promise.all([
    format_factorial_typology_output(input.text, input.name, apriori, opts),
    format_torder_file(input.text, apriori, opts),
    settings.ftSumFile ? format_ft_sum(input.text, apriori, opts) : null,
    settings.ftCompactFile ? format_compact_sum_output(input.text, apriori, opts) : null,
  ])

  // VB6 reopens ResultsFor<name>.htm for output and writes no tableaux to it for FT.
  outputs.remove([names.html])
  const files: OutputFile[] = [
    { name: names.draft, text: draft },
    { name: names.tOrder, text: tOrder },
  ]
  if (ftSum !== null) files.push({ name: names.ftSum, text: ftSum })
  if (compactSum !== null) files.push({ name: names.compactSum, text: compactSum })
  outputs.write(files)

  await showWarnings(msgBox, result.warnings, [duplicates.prompt])
  return true
}
