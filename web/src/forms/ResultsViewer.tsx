/**
 * VB6's internal viewer (`txtViewOutput`, View ▸ View result in OTSoft): the output text fills
 * the main window in place of its controls, until "Return to main menu".
 *
 * Web addition: the shown file, and the whole `FilesFor<name>` folder, can be downloaded here.
 */
import { useOutputFiles } from '../session/outputFiles.tsx'
import { CommandButton } from '../ui/controls.tsx'

export function ResultsViewer({ fileName }: { fileName: string }) {
  const outputs = useOutputFiles()
  const file = outputs.get(fileName)

  return (
    <div className="results-viewer" data-testid="results-viewer">
      <div className="viewer-toolbar">
        <span className="viewer-file">{fileName}</span>
        <CommandButton
          caption={`Download ${fileName}`}
          disabled={!file}
          onClick={() => void outputs.download(fileName)}
        />
        <CommandButton
          caption={`Download ${outputs.folder} (.zip)`}
          disabled={outputs.files.length === 0}
          onClick={() => void outputs.downloadFolder()}
        />
      </div>
      <pre className="viewer-text" tabIndex={0} aria-label={fileName}>
        {file?.text ?? ''}
      </pre>
    </div>
  )
}
