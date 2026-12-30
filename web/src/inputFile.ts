import type { InputEncoding } from './types.ts'
import { decode_input_bytes } from './wasm.ts'

/** Decode uploaded file bytes (in Rust) into text plus the encoding to mirror in downloads. */
export function decodeInputFile(buffer: ArrayBuffer): { text: string; encoding: InputEncoding } {
  const decoded = decode_input_bytes(new Uint8Array(buffer))
  try {
    return { text: decoded.text, encoding: decoded.encoding as InputEncoding }
  } finally {
    decoded.free()
  }
}
