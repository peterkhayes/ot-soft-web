/**
 * "Make or edit a file containing a priori rankings" (VB6
 * `APrioriRankings.PrintOutTemplateForAPrioriRankings`), shared by the main window's and the
 * learner windows' A Priori Rankings menus.
 */
import type { InputFile } from '../session/inputFile.ts'
import { outputFileNames, outputPath } from '../session/inputFile.ts'
import type { OutputFiles } from '../session/outputFiles.tsx'
import type { MsgBoxFn } from '../ui/msgBox.tsx'
import { format_apriori_template } from '../wasm.ts'
import type { FileEditorWindowProps } from './FileEditorWindow.tsx'
import { aprioriTemplatePrepared } from './main/messages.ts'

export interface AprioriFileContext {
  input: InputFile
  outputs: OutputFiles
  msgBox: MsgBoxFn
  /** Open a file for editing (VB6: Excel or the default `.txt` program). */
  openEditor: (props: Omit<FileEditorWindowProps, 'onClose'>) => void
  /** VB6 shows "Working..." in the main window's progress box while writing the template. */
  onProgress?: (text: string) => void
}

/**
 * Edit `<name>APriori.txt`, first writing a template (and asking whether to edit it) if there
 * is none. VB6 callers then turn a priori rankings on, whatever happened here.
 */
export async function makeOrEditAprioriFile({
  input,
  outputs,
  msgBox,
  openEditor,
  onProgress,
}: AprioriFileContext): Promise<void> {
  const name = outputFileNames(input.name).apriori
  const edit = (text: string) =>
    openEditor({
      fileName: name,
      initialText: text,
      onSave: (saved) => outputs.write([{ name, text: saved, persist: true }]),
    })

  const existing = outputs.get(name)
  if (existing) {
    edit(existing.text)
    return
  }
  onProgress?.('Working...')
  const template = await format_apriori_template(input.text)
  outputs.write([{ name, text: template, persist: true }])
  onProgress?.('')
  const answer = await msgBox(aprioriTemplatePrepared(outputPath(input.name, name)), {
    buttons: 'yesNo',
    icon: 'information',
  })
  if (answer === 'yes') edit(template)
}
