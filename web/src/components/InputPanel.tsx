import { useRef, useState } from 'react'

import { TINY_EXAMPLE } from '../constants.ts'
import { DEFAULT_INPUT_ENCODING } from '../contexts/inputEncodingContext.ts'
import type { InputEncoding } from '../types.ts'
import { decode_input_bytes, parse_tableau, type TableauData } from '../wasm.ts'

interface InputPanelProps {
  onTableauLoaded: (
    tableau: TableauData,
    text: string,
    filename: string,
    encoding: InputEncoding,
  ) => void
  onParseError: (error: string) => void
  onReset: () => void
  loadedFilename: string | null
}

function InputPanel({ onTableauLoaded, onParseError, onReset, loadedFilename }: InputPanelProps) {
  const fileInputRef = useRef<HTMLInputElement>(null)
  const [isDragging, setIsDragging] = useState(false)

  async function parseAndLoad(text: string, filename: string, encoding: InputEncoding) {
    try {
      onTableauLoaded(await parse_tableau(text), text, filename, encoding)
    } catch (err) {
      console.error('Parse error:', err)
      onParseError(String(err))
    }
  }

  async function loadFile(file: File) {
    let decoded: { text: string; encoding: InputEncoding }
    try {
      decoded = await decode_input_bytes(new Uint8Array(await file.arrayBuffer()))
    } catch (err) {
      onParseError('Error reading file: ' + String(err))
      return
    }
    await parseAndLoad(decoded.text, file.name, decoded.encoding)
  }

  function handleFileChange(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0]
    if (file) void loadFile(file)
  }

  function handleLoadExample() {
    void parseAndLoad(TINY_EXAMPLE, 'TinyIllustrativeFile.txt', DEFAULT_INPUT_ENCODING)
  }

  function handleDragOver(event: React.DragEvent<HTMLElement>) {
    event.preventDefault()
    setIsDragging(true)
  }

  function handleDragLeave() {
    setIsDragging(false)
  }

  function handleDrop(event: React.DragEvent<HTMLElement>) {
    event.preventDefault()
    setIsDragging(false)
    const file = event.dataTransfer.files?.[0]
    if (file) void loadFile(file)
  }

  return (
    <section className="input-panel">
      <div className="panel-header">
        <h2>Tableau Input</h2>
        <span className="panel-number">01</span>
      </div>
      <p className="input-instruction">
        Load a tab-delimited OT tableau file or begin with an example
      </p>

      <div className="file-upload-area">
        <input
          type="file"
          ref={fileInputRef}
          accept=".txt"
          className="file-input-hidden"
          id="fileInput"
          data-testid="file-input"
          onChange={handleFileChange}
        />
        {loadedFilename ? (
          <div
            className={`file-loaded-display${isDragging ? ' file-loaded-display--dragging' : ''}`}
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
            onDrop={handleDrop}
            aria-label="Drop a file here to replace the current file"
          >
            <svg
              className="file-loaded-icon"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.5"
              aria-hidden="true"
            >
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
              <polyline points="14 2 14 8 20 8"></polyline>
            </svg>
            <span className="file-loaded-name">{loadedFilename}</span>
            <button className="file-loaded-change" onClick={onReset}>
              Change file
            </button>
          </div>
        ) : (
          <label
            htmlFor="fileInput"
            className={`file-upload-label${isDragging ? ' file-upload-label--dragging' : ''}`}
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
            onDrop={handleDrop}
            aria-label="Choose a file or drag and drop"
          >
            <svg
              className="upload-icon"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.5"
              aria-hidden="true"
            >
              <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
              <polyline points="17 8 12 3 7 8"></polyline>
              <line x1="12" y1="3" x2="12" y2="15"></line>
            </svg>
            <span className="upload-text">Choose file</span>
            <span className="upload-hint">or drag and drop</span>
          </label>
        )}
      </div>

      {!loadedFilename && (
        <>
          <div className="divider-with-text">
            <span>or</span>
          </div>

          <button className="secondary-button" onClick={handleLoadExample}>
            Load Example Tableau
          </button>
        </>
      )}
    </section>
  )
}

export default InputPanel
