import { createContext, useCallback, useContext } from 'react'

import { downloadBytesFile } from '../utils'
import { encode_output } from '../wasm.ts'
import { useInputEncoding } from './inputEncodingContext.ts'

/** Saves bytes as a file. Injectable so tests can intercept downloads. */
export type DownloadBytesFn = (bytes: Uint8Array<ArrayBuffer>, filename: string) => void

export interface DownloadOptions {
  /** The content is Rust-generated HTML (its charset `<meta>` follows the encoding). */
  html?: boolean
}

/**
 * Downloads text, encoded (in Rust) like the loaded input file. The content may still be
 * computing (e.g. a formatter call to the engine).
 *
 * Never rejects: a failure (from the content, or a character the input file's encoding cannot
 * hold) is logged and shown in an alert.
 */
export type DownloadFn = (
  content: string | Promise<string>,
  filename: string,
  options?: DownloadOptions,
) => Promise<void>

export const DownloadContext = createContext<DownloadBytesFn>(downloadBytesFile)
export const DownloadProvider = DownloadContext.Provider

export function useDownload(): DownloadFn {
  const downloadBytes = useContext(DownloadContext)
  const encoding = useInputEncoding()
  return useCallback(
    async (content, filename, options) => {
      try {
        const bytes = await encode_output(await content, encoding, options?.html ?? false)
        downloadBytes(new Uint8Array(bytes), filename)
      } catch (err) {
        console.error(`Error generating ${filename}:`, err)
        alert(`Error generating ${filename}: ${String(err)}`)
      }
    },
    [downloadBytes, encoding],
  )
}
