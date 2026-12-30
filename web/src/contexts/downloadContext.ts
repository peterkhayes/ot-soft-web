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

/** Downloads text, encoded (in Rust) like the loaded input file. */
export type DownloadFn = (content: string, filename: string, options?: DownloadOptions) => void

export const DownloadContext = createContext<DownloadBytesFn>(downloadBytesFile)
export const DownloadProvider = DownloadContext.Provider

/** Throws a `WasmError` if the content has a character the input file's encoding cannot hold. */
export function useDownload(): DownloadFn {
  const downloadBytes = useContext(DownloadContext)
  const encoding = useInputEncoding()
  return useCallback(
    (content, filename, options) => {
      const bytes = encode_output(content, encoding, options?.html ?? false)
      downloadBytes(new Uint8Array(bytes), filename)
    },
    [downloadBytes, encoding],
  )
}
