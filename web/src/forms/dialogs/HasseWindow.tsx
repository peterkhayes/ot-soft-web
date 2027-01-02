/**
 * VB6 `frmHasse`: the Hasse diagram of the last ranking, drawn from `<name>Hasse.txt`.
 * View ▸ Fit image to screen / View image at original size toggle the image size.
 *
 * Web: VB6 draws `<name>Hasse.gif` with GraphViz; here the image is drawn in the page and can be
 * downloaded. "View image with MSPaint" and "Exit OTSoft" have no browser counterpart.
 */
import { useState } from 'react'

import { useBlobDownload } from '../../contexts/blobDownloadContext.ts'
import { CommandButton } from '../../ui/controls.tsx'
import { Window } from '../../ui/Window.tsx'
import { HasseImage, pngBlob, svgBlob } from '../HasseImage.tsx'

interface HasseWindowProps {
  dot: string
  /** Base name of the image files, VB6 `<name>Hasse`. */
  imageName: string
  onClose: () => void
}

export function HasseWindow({ dot, imageName, onClose }: HasseWindowProps) {
  const [fit, setFit] = useState(false)
  const [svg, setSvg] = useState<SVGSVGElement | null>(null)
  const blobDownload = useBlobDownload()

  return (
    <Window
      title="OTSoft 2.7 - Hasse Diagram"
      onClose={onClose}
      className="hasse-window"
      testId="hasse-window"
      menus={[
        {
          caption: '&View',
          items: [
            { caption: '&Fit image to screen', visible: !fit, onClick: () => setFit(true) },
            {
              caption: 'View image at &original size',
              visible: fit,
              onClick: () => setFit(false),
            },
          ],
        },
        { caption: '&Close this window', onClick: onClose },
      ]}
    >
      <HasseImage dot={dot} fit={fit} onRendered={setSvg} />
      <div className="dialog-buttons">
        <CommandButton
          caption={`Download ${imageName}.svg`}
          disabled={!svg}
          onClick={() => svg && blobDownload(svgBlob(svg), `${imageName}.svg`)}
        />
        <CommandButton
          caption={`Download ${imageName}.png`}
          disabled={!svg}
          onClick={() => {
            if (!svg) return
            pngBlob(svg).then(
              (blob) => blobDownload(blob, `${imageName}.png`),
              (err: unknown) => alert(String(err)),
            )
          }}
        />
      </div>
    </Window>
  )
}
