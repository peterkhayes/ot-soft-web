/**
 * The files VB6 would have written into `FilesFor<name>`, kept in memory for the loaded file.
 *
 * Runs `write` their outputs here under VB6's file names; the viewer reads them, and the user
 * downloads them one at a time or as `FilesFor<name>.zip`. Files the user makes or edits (a
 * priori rankings, parameter files) are written with `persist`, so they survive a page reload,
 * as they would on disk. Remount the provider (key it by the folder) when another file is opened.
 */
import { createContext, type ReactNode, useCallback, useContext, useMemo, useState } from 'react'

import { DownloadContext, useDownload } from '../contexts/downloadContext.ts'
import { useInputEncoding } from '../contexts/inputEncodingContext.ts'
import { zip_text_files } from '../wasm.ts'

export interface OutputFile {
  /** VB6 file name, e.g. `TinyIllustrativeFileDraftOutput.txt`. */
  name: string
  text: string
  /** Rust-generated HTML (its charset `<meta>` follows the download encoding). */
  html?: boolean
  /** Keep in the browser across page loads (files the user makes or edits). */
  persist?: boolean
}

export interface OutputFiles {
  /** `FilesFor<name>`. */
  folder: string
  /** Every file written so far, oldest first. */
  files: OutputFile[]
  get(name: string): OutputFile | undefined
  /** Add or overwrite files. */
  write(files: OutputFile[]): void
  /** Delete files (VB6 truncating a file it is about to rewrite differently). */
  remove(names: string[]): void
  download(name: string): Promise<void>
  /** Download the whole folder as `FilesFor<name>.zip`. */
  downloadFolder(): Promise<void>
}

const OutputFilesContext = createContext<OutputFiles | null>(null)

export function useOutputFiles(): OutputFiles {
  const value = useContext(OutputFilesContext)
  if (!value) throw new Error('useOutputFiles() needs an <OutputFilesProvider>')
  return value
}

const storageKey = (folder: string) => `otsoft:files:${folder}`

function readPersisted(folder: string): OutputFile[] {
  try {
    const parsed = JSON.parse(localStorage.getItem(storageKey(folder)) ?? '[]') as unknown
    if (!Array.isArray(parsed)) return []
    return parsed.filter(
      (f): f is OutputFile =>
        typeof f === 'object' &&
        f !== null &&
        typeof (f as OutputFile).name === 'string' &&
        typeof (f as OutputFile).text === 'string',
    )
  } catch {
    return []
  }
}

function savePersisted(folder: string, files: OutputFile[]) {
  try {
    const kept = files.filter((f) => f.persist)
    if (kept.length > 0) localStorage.setItem(storageKey(folder), JSON.stringify(kept))
    else localStorage.removeItem(storageKey(folder))
  } catch {
    // Quota exceeded: keep the files in memory only.
  }
}

export function OutputFilesProvider({ folder, children }: { folder: string; children: ReactNode }) {
  const [files, setFiles] = useState<OutputFile[]>(() => readPersisted(folder))
  const download = useDownload()
  const downloadBytes = useContext(DownloadContext)
  const encoding = useInputEncoding()

  const update = useCallback(
    (change: (prev: OutputFile[]) => OutputFile[]) => {
      setFiles((prev) => {
        const next = change(prev)
        if (prev.some((f) => f.persist) || next.some((f) => f.persist)) {
          savePersisted(folder, next)
        }
        return next
      })
    },
    [folder],
  )

  const write = useCallback(
    (written: OutputFile[]) =>
      update((prev) => {
        const names = new Set(written.map((f) => f.name))
        return [...prev.filter((f) => !names.has(f.name)), ...written]
      }),
    [update],
  )

  const remove = useCallback(
    (names: string[]) => update((prev) => prev.filter((f) => !names.includes(f.name))),
    [update],
  )

  const value = useMemo<OutputFiles>(() => {
    const get = (name: string) => files.find((f) => f.name === name)
    return {
      folder,
      files,
      get,
      write,
      remove,
      download: async (name) => {
        const file = get(name)
        if (file) await download(file.text, file.name, { html: file.html })
      },
      downloadFolder: async () => {
        try {
          const zip = await zip_text_files(
            files.map((f) => ({ path: `${folder}/${f.name}`, text: f.text, html: !!f.html })),
            encoding,
          )
          downloadBytes(new Uint8Array(zip), `${folder}.zip`)
        } catch (err) {
          console.error(`Error generating ${folder}.zip:`, err)
          alert(`Error generating ${folder}.zip: ${String(err)}`)
        }
      },
    }
  }, [folder, files, write, remove, download, downloadBytes, encoding])

  return <OutputFilesContext.Provider value={value}>{children}</OutputFilesContext.Provider>
}
