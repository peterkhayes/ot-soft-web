import '../style.css'

import { useEffect, useState } from 'react'

import { InputEncodingProvider } from './contexts/inputEncodingContext.ts'
import { MainWindow } from './forms/main/MainWindow.tsx'
import type { InputFile } from './session/inputFile.ts'
import { outputFolderName } from './session/inputFile.ts'
import { OutputFilesProvider } from './session/outputFiles.tsx'
import {
  readRecentFiles,
  rememberRecentFile,
  TINY_ILLUSTRATIVE_FILE,
} from './session/recentFiles.ts'
import { MsgBoxProvider, useMsgBox } from './ui/msgBox.tsx'
import {
  decode_input_bytes,
  dismissInternalError,
  initWasm,
  parse_tableau,
  useInternalError,
} from './wasm.ts'

const REPO_FILE_URL = 'https://github.com/peterkhayes/ot-soft-web/blob/main/'

function Footer() {
  return (
    <footer className="site-footer">
      OTSoft Web, a port of OTSoft 2.7 ·{' '}
      <a href={REPO_FILE_URL + 'README.md'} target="_blank" rel="noopener noreferrer">
        About this port
      </a>{' '}
      ·{' '}
      <a href={REPO_FILE_URL + 'ENCODING.md'} target="_blank" rel="noopener noreferrer">
        Text encoding
      </a>
    </footer>
  )
}

/** The working file and the recent-files list. VB6 reopens the last file at startup. */
function Desktop() {
  const msgBox = useMsgBox()
  const [recentFiles, setRecentFiles] = useState<InputFile[]>(readRecentFiles)
  const [input, setInput] = useState<InputFile>(() => recentFiles[0] ?? TINY_ILLUSTRATIVE_FILE)
  const internalError = useInternalError()

  /** Make `file` the working file if it parses; otherwise show the parser's message. */
  async function adoptFile(file: InputFile): Promise<boolean> {
    try {
      await parse_tableau(file.text)
    } catch (err) {
      await msgBox(String(err), { icon: 'exclamation' })
      return false
    }
    setInput(file)
    setRecentFiles((recent) => rememberRecentFile(recent, file))
    return true
  }

  async function openFile(file: File) {
    try {
      const { text, encoding } = await decode_input_bytes(new Uint8Array(await file.arrayBuffer()))
      await adoptFile({ name: file.name, text, encoding })
    } catch (err) {
      await msgBox(`Error reading ${file.name}: ${String(err)}`, { icon: 'exclamation' })
    }
  }

  return (
    <InputEncodingProvider value={input.encoding}>
      <div className="desktop">
        {internalError && (
          <div className="status-message status-message--error" role="alert">
            {internalError}{' '}
            <button type="button" className="command-button" onClick={dismissInternalError}>
              Dismiss
            </button>
          </div>
        )}
        <OutputFilesProvider
          key={outputFolderName(input.name)}
          folder={outputFolderName(input.name)}
        >
          <MainWindow
            // A new file starts the main window afresh, as VB6 relabels everything for it.
            key={input.name}
            input={input}
            recentFiles={recentFiles}
            onOpenFile={(file) => void openFile(file)}
            onOpenRecent={(file) => void adoptFile(file)}
            onEditInput={(text) => adoptFile({ ...input, text })}
          />
        </OutputFilesProvider>
        <Footer />
      </div>
    </InputEncodingProvider>
  )
}

function App() {
  const [ready, setReady] = useState(false)
  const [error, setError] = useState<string | null>(null)

  useEffect(() => {
    initWasm().then(
      () => setReady(true),
      (err: unknown) => {
        console.error('Failed to load WASM module:', err)
        setError('Error loading WebAssembly module. Check console for details.')
      },
    )
  }, [])

  if (error || !ready) {
    return (
      <div className="desktop">
        <div className={`status-message${error ? ' status-message--error' : ''}`}>
          {error ?? 'Starting OTSoft…'}
        </div>
      </div>
    )
  }

  return (
    <MsgBoxProvider>
      <Desktop />
    </MsgBoxProvider>
  )
}

export default App
