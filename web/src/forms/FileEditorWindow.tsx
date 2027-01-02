/**
 * Stands in for VB6 opening a text file in the user's editor (Notepad/Excel): a window titled
 * with the file name, holding its text. Save keeps the text in the browser; the file can also
 * be replaced from disk or downloaded.
 */
import { useRef, useState } from 'react'

import { useDownload } from '../contexts/downloadContext.ts'
import { CommandButton } from '../ui/controls.tsx'
import { Window } from '../ui/Window.tsx'
import { decode_input_bytes } from '../wasm.ts'

export interface FileEditorWindowProps {
  /** The VB6 file name, e.g. `TinyIllustrativeFileAprioriRankings.txt`. */
  fileName: string
  initialText: string
  /** Instructions VB6 showed when it opened the file. */
  note?: string
  onSave: (text: string) => void
  onClose: () => void
  /** Save button caption. */
  saveCaption?: string
}

export function FileEditorWindow({
  fileName,
  initialText,
  note,
  onSave,
  onClose,
  saveCaption = '&Save',
}: FileEditorWindowProps) {
  const [text, setText] = useState(initialText)
  const uploadRef = useRef<HTMLInputElement>(null)
  const download = useDownload()

  async function replaceFromFile(file: File) {
    try {
      const { text: decoded } = await decode_input_bytes(new Uint8Array(await file.arrayBuffer()))
      setText(decoded)
    } catch (err) {
      alert(`Error reading ${file.name}: ${String(err)}`)
    }
  }

  return (
    <Window title={fileName} onClose={onClose} className="editor-window" testId="file-editor">
      {note && <p className="editor-note">{note}</p>}
      <textarea
        className="editor-text"
        aria-label={fileName}
        value={text}
        spellCheck={false}
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          // Tab-delimited files: Tab types a tab instead of leaving the box.
          if (e.key !== 'Tab' || e.shiftKey || e.ctrlKey || e.altKey || e.metaKey) return
          e.preventDefault()
          const el = e.currentTarget
          const { selectionStart, selectionEnd } = el
          const next = text.slice(0, selectionStart) + '\t' + text.slice(selectionEnd)
          setText(next)
          requestAnimationFrame(() => el.setSelectionRange(selectionStart + 1, selectionStart + 1))
        }}
      />
      <input
        ref={uploadRef}
        type="file"
        accept=".txt,text/plain"
        className="visually-hidden"
        tabIndex={-1}
        data-testid="file-editor-upload"
        onChange={(e) => {
          const file = e.target.files?.[0]
          if (file) void replaceFromFile(file)
          e.target.value = ''
        }}
      />
      <div className="dialog-buttons">
        <CommandButton caption="&Open a file instead…" onClick={() => uploadRef.current?.click()} />
        <CommandButton caption="&Download" onClick={() => void download(text, fileName)} />
        <span className="spacer" />
        <CommandButton
          caption={saveCaption}
          isDefault
          onClick={() => {
            onSave(text)
            onClose()
          }}
        />
        <CommandButton caption="Cancel" onClick={onClose} />
      </div>
    </Window>
  )
}
