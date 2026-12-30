/**
 * Generic discriminated union for algorithm result states.
 * Success branch: T with `error?: undefined`.
 * Error branch: `{ error: string }` with all T keys as `?: undefined`.
 * Discriminate with `result.error` — falsy means success.
 */
export type ResultState<T> =
  | (T & { error?: undefined })
  | ({ error: string } & { [K in keyof T]?: undefined })

/**
 * Encoding of an input file, as reported by Rust `decode_input_bytes` and accepted by
 * `encode_output`. Downloads mirror it.
 */
export type InputEncoding = 'windows-1252' | 'utf-8' | 'utf-8-bom'

/** Classical OT ranking algorithms (VB6 Constraint Demotion variants). */
export type ClassicalAlgorithm = 'rcd' | 'bcd' | 'bcd-specific' | 'lfcd'
