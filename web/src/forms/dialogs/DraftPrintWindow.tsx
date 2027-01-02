/**
 * VB6 `frmPrinting` ("Options for Draft Printing"). VB6 prints `<name>DraftOutput.txt` line by
 * line with `Printer.Zoom`; here the text goes into a hidden iframe as monospace `<pre>` and the
 * browser's print dialog takes over (so "Switch printers" stays the VB6 "disabled" message).
 */
import './dialogs.css'

import { useState } from 'react'

import { outputPath } from '../../session/inputFile.ts'
import { CommandButton, Frame, OptionButton } from '../../ui/controls.tsx'
import { useMsgBox } from '../../ui/msgBox.tsx'
import { Window } from '../../ui/Window.tsx'

type Orientation = 'portrait' | 'landscape'

const DEFAULT_REDUCTION = '80'
const DRAFT_SUFFIX = 'DraftOutput.txt'
/** Base font size (pt) at 100% reduction. */
const BASE_FONT_PT = 10

/** The document printed in the iframe: the draft text at `reduction` percent. */
export function draftPrintHtml({
  text,
  orientation,
  reduction,
}: {
  text: string
  orientation: Orientation
  reduction: number
}): string {
  const escaped = text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
  const pt = (BASE_FONT_PT * reduction) / 100
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
@page { size: ${orientation}; margin: 0.6in 0.5in; }
body { margin: 0; }
pre { font-family: monospace; font-size: ${pt}pt; margin: 0; white-space: pre; }
</style></head><body><pre>${escaped}</pre></body></html>`
}

/** Print `html` through a temporary hidden iframe. */
function printHtml(html: string) {
  const iframe = document.createElement('iframe')
  iframe.style.cssText = 'position:fixed;width:0;height:0;border:0;visibility:hidden'
  iframe.srcdoc = html
  iframe.onload = () => {
    iframe.contentWindow?.addEventListener('afterprint', () => iframe.remove())
    iframe.contentWindow?.print()
  }
  document.body.append(iframe)
}

/** VB6 `Val` on the reduction box; unusable values print at full size. */
function reductionPercent(text: string): number {
  const n = parseFloat(text)
  return n > 0 ? n : 100
}

export function DraftPrintWindow({
  draftText,
  fileName,
  onClose,
}: {
  draftText: string | undefined
  fileName: string
  onClose: () => void
}) {
  const [reduction, setReduction] = useState(DEFAULT_REDUCTION)
  const [orientation, setOrientation] = useState<Orientation>('portrait')
  const msgBox = useMsgBox()

  async function print() {
    if (draftText === undefined) {
      const name = fileName.endsWith(DRAFT_SUFFIX)
        ? fileName.slice(0, -DRAFT_SUFFIX.length)
        : fileName
      await msgBox(
        `Sorry, I can't find the file needed to draft-print your results, ${outputPath(`${name}.txt`, fileName)}.  Click OK to continue.`,
        { icon: 'exclamation' },
      )
      return
    }
    printHtml(
      draftPrintHtml({ text: draftText, orientation, reduction: reductionPercent(reduction) }),
    )
  }

  return (
    <Window
      title="OTSoft 2.7 - Print in Draft Mode"
      onClose={onClose}
      className="draft-print-window"
      testId="draft-print-window"
    >
      <Frame caption="Reduction">
        <div className="draft-print-reduction">
          <label htmlFor="draft-print-reduction">
            Specify a number for how much reduction you want in the printed output. 100 = full size;
            less than 100 is reduced-size print.
          </label>
          <input
            id="draft-print-reduction"
            type="text"
            value={reduction}
            onChange={(e) => setReduction(e.target.value)}
          />
        </div>
      </Frame>
      <Frame caption="Page Orientation">
        <div className="draft-print-orientation">
          <OptionButton
            caption="Portrait"
            name="draft-orientation"
            checked={orientation === 'portrait'}
            onSelect={() => setOrientation('portrait')}
          />
          <OptionButton
            caption="Landscape"
            name="draft-orientation"
            checked={orientation === 'landscape'}
            onSelect={() => setOrientation('landscape')}
          />
        </div>
      </Frame>
      <div className="draft-print-buttons">
        <CommandButton
          caption="&Switch printers"
          onClick={() =>
            void msgBox(
              'Switching printers is now a disabled function -- sorry!  You can use Windows to pick a default printer, or else use your word processor to open one of your output files (see folder FilesForXXX) and print it from there. Click OK to continue.',
            )
          }
        />
        <CommandButton caption="E&xit this menu" onClick={onClose} />
      </div>
      <CommandButton
        className="draft-print-main"
        caption="&Print draft output for the current file"
        onClick={() => void print()}
      />
    </Window>
  )
}
