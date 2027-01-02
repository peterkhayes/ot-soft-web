/**
 * Plain data shared by the main thread and the engine worker.
 *
 * Everything here is structured-cloneable: no WASM objects ever cross `postMessage`.
 */

/** Writable fields of a WASM options class (methods dropped), every one optional. */
export type OptionsInit<T> = {
  -readonly [K in keyof T as T[K] extends (...args: never[]) => unknown ? never : K]?: T[K]
}

/** A parsed tableau, copied out of the Rust `Tableau`. The tableau text stays the source of truth. */
export interface TableauData {
  constraints: ConstraintData[]
  forms: FormData[]
}

export interface ConstraintData {
  abbrev: string
  fullName: string
}

export interface FormData {
  input: string
  candidates: CandidateData[]
}

export interface CandidateData {
  form: string
  frequency: number
  /** One entry per constraint, in tableau order. */
  violations: number[]
}

/** `Error.name` of errors thrown by Rust `OtError` (see `rust/src/error.rs`). */
export const OT_ERROR_NAME = 'OtError'

/** An error thrown in the worker, as posted to the main thread. */
export type EngineFailure =
  /** A Rust `OtError` (user input reached a failure path). */
  | { kind: 'ot'; code: string; message: string }
  /** A Rust panic: the module is trapped and the worker must be replaced. */
  | { kind: 'panic'; message: string }
  /** Any other exception (a bug in the worker's own code). */
  | { kind: 'other'; message: string }

/**
 * The first message to a new worker: the compiled WASM module. The main thread compiles it once,
 * downloading it while the worker script loads, and reuses it for every replacement worker.
 */
export interface EngineInit {
  type: 'init'
  module: WebAssembly.Module
}

/** Messages from the main thread to the worker, after {@link EngineInit}. */
export type EngineRequest =
  | { type: 'call'; id: number; name: string; args: unknown[] }
  | { type: 'job'; id: number; name: string; args: unknown[] }
  | { type: 'cancel'; id: number }

/** Messages from the worker to the main thread. */
export type EngineResponse =
  | { type: 'ready' }
  | { type: 'init-failed'; message: string }
  | { type: 'result'; id: number; value: unknown }
  | { type: 'failure'; id: number; failure: EngineFailure }
  | { type: 'progress'; id: number; completed: number; total: number; text: string }
