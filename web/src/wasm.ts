/**
 * The single gateway to the Rust/WASM module.
 *
 * Every panel imports WASM functions and classes from here instead of `pkg/ot_soft.js`.
 * That gives us one place to:
 *
 * 1. Turn Rust `OtError`s (JS `Error` with `name === 'OtError'` and a `code`) into a
 *    `WasmError` whose message is ready to show in a panel's existing error display.
 * 2. Recover from Rust panics. A panic traps the module (`WebAssembly.RuntimeError`) and
 *    leaves it unusable, so we report "Internal error — please report" with the panic
 *    message, load a fresh module instance, and bump `generation` so React can rebuild
 *    anything that held objects from the dead instance.
 *
 * The wrappers below always dispatch to the *live* instance, so call sites never see the swap.
 */
import { useSyncExternalStore } from 'react'

import * as initial from '../pkg/ot_soft.js'
import glueUrl from '../pkg/ot_soft.js?url'
import wasmBinaryUrl from '../pkg/ot_soft_bg.wasm?url'

type WasmModule = typeof initial

/** `Error.name` of errors thrown by Rust `OtError` (see `rust/src/error.rs`). */
export const OT_ERROR_NAME = 'OtError'

/** Prefix of every internal-error message shown to users. */
export const INTERNAL_ERROR_PREFIX = 'Internal error — please report'

export type WasmErrorKind = 'ot' | 'internal'

/** What callers of any exported WASM function can catch. `String(err)` is the plain message. */
export class WasmError extends Error {
  readonly kind: WasmErrorKind
  /** Stable `OtError` code (`kind === 'ot'`), or `'internal_error'`. */
  readonly code: string

  constructor(kind: WasmErrorKind, code: string, message: string) {
    super(message)
    this.name = 'WasmError'
    this.kind = kind
    this.code = code
  }

  override toString(): string {
    return this.message
  }
}

// ─── Live instance state ────────────────────────────────────────────────────

let live: WasmModule = initial
let generation = 0
let internalError: string | null = null
let reinitInFlight: Promise<void> | null = null
const listeners = new Set<() => void>()

function notify() {
  listeners.forEach((l) => l())
}

function subscribe(listener: () => void) {
  listeners.add(listener)
  return () => {
    listeners.delete(listener)
  }
}

/** Initialize the first module instance. Call once at startup. */
export async function initWasm(): Promise<void> {
  await initial.default()
}

/** Number of times the module was re-created after a panic (0 = original instance). */
export function useWasmGeneration(): number {
  return useSyncExternalStore(subscribe, () => generation)
}

/** Latest internal-error message, until dismissed. */
export function useInternalError(): string | null {
  return useSyncExternalStore(subscribe, () => internalError)
}

export function dismissInternalError() {
  internalError = null
  notify()
}

// ─── Error classification and recovery ─────────────────────────────────────

function isOtError(e: unknown): e is Error & { code: string } {
  return (
    e instanceof Error &&
    e.name === OT_ERROR_NAME &&
    typeof (e as { code?: unknown }).code === 'string'
  )
}

function readPanicMessage(): string {
  try {
    return live.last_panic_message() ?? 'no panic message captured'
  } catch {
    return 'panic message unavailable'
  }
}

/** Load a fresh module instance. Cache-busting the glue URL gives it its own module state. */
async function createFreshInstance(): Promise<WasmModule> {
  const separator = glueUrl.includes('?') ? '&' : '?'
  const fresh = (await import(
    /* @vite-ignore */ `${glueUrl}${separator}instance=${generation + 1}`
  )) as WasmModule
  await fresh.default({ module_or_path: wasmBinaryUrl })
  return fresh
}

function reinitialize(): Promise<void> {
  reinitInFlight ??= createFreshInstance()
    .then((fresh) => {
      live = fresh
      generation += 1
    })
    .catch((err) => {
      console.error('Failed to re-create WASM module:', err)
      internalError = `${internalError ?? INTERNAL_ERROR_PREFIX}. The analysis engine could not be restarted; reload the page.`
    })
    .finally(() => {
      reinitInFlight = null
      notify()
    })
  return reinitInFlight
}

/**
 * Normalize anything thrown by WASM. `OtError`s pass through as `WasmError`s; a
 * `WebAssembly.RuntimeError` (Rust panic) records the message and re-creates the module.
 * Anything else is returned unchanged.
 */
export function handleWasmError(e: unknown): unknown {
  if (e instanceof WasmError) return e
  if (isOtError(e)) return new WasmError('ot', e.code, e.message)
  if (e instanceof WebAssembly.RuntimeError) {
    const message = `${INTERNAL_ERROR_PREFIX}: ${readPanicMessage()}`
    console.error(message, e)
    internalError = message
    void reinitialize()
    return new WasmError('internal', 'internal_error', message)
  }
  return e
}

/** Run `fn` against WASM, translating its errors with {@link handleWasmError}. */
export function callWasm<T>(fn: () => T): T {
  try {
    return fn()
  } catch (e) {
    throw handleWasmError(e)
  }
}

// ─── Exported API: live-dispatching wrappers ─────────────────────────────────

type AnyFn = (...args: never[]) => unknown
type FunctionName = {
  [K in keyof WasmModule]: WasmModule[K] extends AnyFn
    ? WasmModule[K] extends abstract new (...a: never[]) => unknown
      ? never
      : K
    : never
}[keyof WasmModule]

function wrapFunction<K extends FunctionName>(name: K): WasmModule[K] {
  const wrapped = (...args: unknown[]) =>
    callWasm(() => (live[name] as unknown as (...a: unknown[]) => unknown)(...args))
  return wrapped as unknown as WasmModule[K]
}

type ClassName =
  | 'FredOptions'
  | 'FtOptions'
  | 'GlaOptions'
  | 'MaxEntOptions'
  | 'NhgOptions'
  | 'FtRunner'
  | 'GlaRunner'
  | 'GlaMultipleRunsRunner'
  | 'MaxEntRunner'
  | 'NhgRunner'

/** Constructors always build objects from the live instance. */
function wrapClass<K extends ClassName>(name: K): WasmModule[K] {
  return new Proxy(initial[name] as object, {
    construct: (_target, args) =>
      callWasm(() => new (live[name] as unknown as new (...a: unknown[]) => object)(...args)),
    get: (_target, prop) => Reflect.get(live[name], prop),
  }) as WasmModule[K]
}

export { AxisMode, DuplicateHandling, InitialRankings } from '../pkg/ot_soft.js'

export const clear_log = wrapFunction('clear_log')
export const format_bcd_html_output = wrapFunction('format_bcd_html_output')
export const format_bcd_output = wrapFunction('format_bcd_output')
export const format_compact_sum_output = wrapFunction('format_compact_sum_output')
export const format_factorial_typology_output = wrapFunction('format_factorial_typology_output')
export const format_ft_sum = wrapFunction('format_ft_sum')
export const format_gla_multiple_runs_output = wrapFunction('format_gla_multiple_runs_output')
export const format_gla_output = wrapFunction('format_gla_output')
export const format_lfcd_html_output = wrapFunction('format_lfcd_html_output')
export const format_lfcd_output = wrapFunction('format_lfcd_output')
export const format_maxent_output = wrapFunction('format_maxent_output')
export const format_nhg_output = wrapFunction('format_nhg_output')
export const format_rcd_html_output = wrapFunction('format_rcd_html_output')
export const format_rcd_output = wrapFunction('format_rcd_output')
export const format_sorted_input_file = wrapFunction('format_sorted_input_file')
export const format_torder_file = wrapFunction('format_torder_file')
export const format_sorted_tableau_for_display = wrapFunction('format_sorted_tableau_for_display')
export const format_stringency_relations_output = wrapFunction('format_stringency_relations_output')
export const fred_hasse_dot = wrapFunction('fred_hasse_dot')
export const get_log = wrapFunction('get_log')
export const gla_hasse_dot = wrapFunction('gla_hasse_dot')
export const gla_model_parameters_template = wrapFunction('gla_model_parameters_template')
export const gla_pairwise_probabilities = wrapFunction('gla_pairwise_probabilities')
export const gla_pairwise_probabilities_json = wrapFunction('gla_pairwise_probabilities_json')
export const decode_input_bytes = wrapFunction('decode_input_bytes')
export const encode_output = wrapFunction('encode_output')
export const parse_tableau = wrapFunction('parse_tableau')
export const run_bcd = wrapFunction('run_bcd')
export const run_factorial_typology = wrapFunction('run_factorial_typology')
export const run_fred = wrapFunction('run_fred')
export const run_gla = wrapFunction('run_gla')
export const run_lfcd = wrapFunction('run_lfcd')
export const run_maxent = wrapFunction('run_maxent')
export const run_nhg = wrapFunction('run_nhg')
export const run_rcd = wrapFunction('run_rcd')
export const validate_learning_schedule = wrapFunction('validate_learning_schedule')
/** Deliberately panics inside Rust; for tests of the recovery path only. */
export const debug_panic = wrapFunction('debug_panic')

export const FredOptions = wrapClass('FredOptions')
export const FtOptions = wrapClass('FtOptions')
export const GlaOptions = wrapClass('GlaOptions')
export const MaxEntOptions = wrapClass('MaxEntOptions')
export const NhgOptions = wrapClass('NhgOptions')
export const FtRunner = wrapClass('FtRunner')
export const GlaRunner = wrapClass('GlaRunner')
export const GlaMultipleRunsRunner = wrapClass('GlaMultipleRunsRunner')
export const MaxEntRunner = wrapClass('MaxEntRunner')
export const NhgRunner = wrapClass('NhgRunner')

export type FredOptions = initial.FredOptions
export type FtOptions = initial.FtOptions
export type GlaOptions = initial.GlaOptions
export type MaxEntOptions = initial.MaxEntOptions
export type NhgOptions = initial.NhgOptions
export type FtRunner = initial.FtRunner
export type GlaRunner = initial.GlaRunner
export type GlaMultipleRunsRunner = initial.GlaMultipleRunsRunner
export type MaxEntRunner = initial.MaxEntRunner
export type NhgRunner = initial.NhgRunner
