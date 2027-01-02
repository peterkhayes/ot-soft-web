/**
 * The single gateway to the Rust/WASM engine, which runs in a Web Worker (`engine/worker.ts`).
 *
 * Every engine function here is async and exchanges plain data only. This module:
 *
 * 1. Turns Rust `OtError`s into a `WasmError` whose message is ready to show in a panel's
 *    existing error display.
 * 2. Recovers from Rust panics. A panic traps the module, so we report "Internal error —
 *    please report" with the panic message, terminate the worker, and start a fresh one.
 *    Requests still pending on the dead worker fail with the same error.
 */
import { useSyncExternalStore } from 'react'

import wasmUrl from '../pkg/ot_soft_bg.wasm?url'
import type { Calls } from './engine/calls.ts'
import type { Jobs } from './engine/jobs.ts'
import type { EngineFailure, EngineInit, EngineRequest, EngineResponse } from './engine/types.ts'

export { AxisMode, DuplicateHandling, InitialRankings } from '../pkg/ot_soft.js'
export type {
  FredOptionsInit,
  FtOptionsInit,
  GlaOptionsInit,
  MaxEntOptionsInit,
  NhgOptionsInit,
} from './engine/calls.ts'
export type { ConstraintData, FormData, OptionsInit, TableauData } from './engine/types.ts'

/** Prefix of every internal-error message shown to users. */
export const INTERNAL_ERROR_PREFIX = 'Internal error — please report'

export type WasmErrorKind = 'ot' | 'internal'

/** What callers of any engine function can catch. `String(err)` is the plain message. */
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

/** Rejection of a job that was cancelled; callers that cancelled can ignore it. */
export class JobCancelledError extends Error {
  constructor() {
    super('Job cancelled')
    this.name = 'JobCancelledError'
  }
}

function internalError(message: string): WasmError {
  return new WasmError('internal', 'internal_error', `${INTERNAL_ERROR_PREFIX}: ${message}`)
}

// ─── Worker lifecycle ───────────────────────────────────────────────────────

interface Pending {
  resolve(value: unknown): void
  reject(error: unknown): void
  onProgress?: ProgressCallback
}

interface Engine {
  worker: Worker
  ready: Promise<void>
  pending: Map<number, Pending>
}

let engine: Engine | null = null
let nextId = 1
let internalErrorMessage: string | null = null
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

let compiled: Promise<WebAssembly.Module> | null = null

/**
 * The compiled WASM module, shared by every worker. Compiling on the main thread lets the
 * download overlap loading the worker script (streaming compilation runs off the main thread).
 */
function compiledModule(): Promise<WebAssembly.Module> {
  compiled ??= WebAssembly.compileStreaming(fetch(wasmUrl))
  return compiled
}

function startEngine(): Engine {
  const worker = new Worker(new URL('./engine/worker.ts', import.meta.url), { type: 'module' })
  const pending = new Map<number, Pending>()
  let isReady = false
  let settleReady!: { resolve(): void; reject(e: Error): void }
  const ready = new Promise<void>((resolve, reject) => {
    settleReady = {
      resolve: () => {
        isReady = true
        resolve()
      },
      reject,
    }
  })
  const started: Engine = { worker, ready, pending }
  compiledModule().then(
    (module) => worker.postMessage({ type: 'init', module } satisfies EngineInit),
    (err: unknown) => settleReady.reject(err instanceof Error ? err : new Error(String(err))),
  )

  worker.onmessage = (event: MessageEvent<EngineResponse>) => {
    const response = event.data
    switch (response.type) {
      case 'ready':
        settleReady.resolve()
        return
      case 'init-failed':
        settleReady.reject(new Error(response.message))
        return
      case 'progress':
        pending.get(response.id)?.onProgress?.(response.completed, response.total, response.text)
        return
      case 'result': {
        const p = pending.get(response.id)
        pending.delete(response.id)
        p?.resolve(response.value)
        return
      }
      case 'failure': {
        const p = pending.get(response.id)
        pending.delete(response.id)
        p?.reject(handleFailure(started, response.failure))
        return
      }
      default: {
        const unreachable: never = response
        console.error('Unknown engine response:', unreachable)
      }
    }
  }
  worker.onerror = (event) => {
    event.preventDefault()
    const message = event.message || 'the analysis engine stopped unexpectedly'
    if (isReady) {
      crash(started, message)
    } else {
      // Failed to load: restarting would fail the same way.
      settleReady.reject(new Error(message))
      for (const p of pending.values()) p.reject(internalError(message))
      pending.clear()
    }
  }
  return started
}

function liveEngine(): Engine {
  engine ??= startEngine()
  return engine
}

/** Translate a worker failure; a panic also replaces the worker. */
function handleFailure(from: Engine, failure: EngineFailure): WasmError {
  switch (failure.kind) {
    case 'ot':
      return new WasmError('ot', failure.code, failure.message)
    case 'panic':
      return crash(from, failure.message)
    case 'other':
      console.error('Engine error:', failure.message)
      return internalError(failure.message)
    default: {
      const unreachable: never = failure
      return internalError(JSON.stringify(unreachable))
    }
  }
}

/** Report a dead worker, fail its pending requests, and start a replacement. */
function crash(dead: Engine, message: string): WasmError {
  const error = internalError(message)
  if (engine !== dead) return error // already replaced
  console.error(error.message)
  dead.worker.terminate()
  internalErrorMessage = error.message
  for (const p of dead.pending.values()) p.reject(error)
  dead.pending.clear()
  engine = startEngine()
  engine.ready.catch((err: unknown) => {
    console.error('Failed to restart the analysis engine:', err)
    internalErrorMessage = `${error.message}. The analysis engine could not be restarted; reload the page.`
    notify()
  })
  notify()
  return error
}

function send<T>(request: EngineRequest, pending: Omit<Pending, 'resolve' | 'reject'> = {}) {
  const live = liveEngine()
  return new Promise<T>((resolve, reject) => {
    live.pending.set(request.id, { ...pending, resolve: resolve as (v: unknown) => void, reject })
    live.worker.postMessage(request)
  })
}

/** Start the engine and load its option defaults. Call once at startup. */
export async function initWasm(): Promise<void> {
  await liveEngine().ready
  optionDefaults = await option_defaults()
}

/** Latest internal-error message, until dismissed. */
export function useInternalError(): string | null {
  return useSyncExternalStore(subscribe, () => internalErrorMessage)
}

export function dismissInternalError() {
  internalErrorMessage = null
  notify()
}

// ─── Calls ──────────────────────────────────────────────────────────────────

type AsyncCall<F> = F extends (...args: infer A) => infer R ? (...args: A) => Promise<R> : never

function call<K extends keyof Calls>(name: K): AsyncCall<Calls[K]> {
  return ((...args: unknown[]) => send({ type: 'call', id: nextId++, name, args })) as AsyncCall<
    Calls[K]
  >
}

export const option_defaults = call('option_defaults')
export const decode_input_bytes = call('decode_input_bytes')
export const encode_output = call('encode_output')
export const zip_text_files = call('zip_text_files')
export const parse_tableau = call('parse_tableau')
export const duplicate_violations_prompt = call('duplicate_violations_prompt')
export const multiple_winners_prompt = call('multiple_winners_prompt')
export const format_apriori_template = call('format_apriori_template')
export const format_apriori_from_strata = call('format_apriori_from_strata')
export const sorted_tableau_for_display = call('sorted_tableau_for_display')
export const nhg_initial_weights_template = call('nhg_initial_weights_template')
export const gla_model_parameters_template = call('gla_model_parameters_template')
export const run_classical = call('run_classical')
export const format_classical_output = call('format_classical_output')
export const format_classical_html_output = call('format_classical_html_output')
export const format_sorted_input_file = call('format_sorted_input_file')
export const format_stringency_relations_output = call('format_stringency_relations_output')
export const format_maxent_output = call('format_maxent_output')
export const format_factorial_typology_output = call('format_factorial_typology_output')
export const format_torder_file = call('format_torder_file')
export const format_ft_sum = call('format_ft_sum')
export const format_compact_sum_output = call('format_compact_sum_output')
/** Deliberately panics inside Rust; for tests of the recovery path only. */
export const debug_panic = call('debug_panic')

export type { ClassicalInput, ClassicalRunResult } from './engine/calls.ts'

type OptionDefaults = Awaited<ReturnType<typeof option_defaults>>
let optionDefaults: OptionDefaults | null = null

/** The Rust defaults of every options class, loaded by {@link initWasm}. */
export function wasmOptionDefaults(): OptionDefaults {
  if (!optionDefaults) throw new Error('wasmOptionDefaults() called before initWasm()')
  return optionDefaults
}

// ─── Jobs ───────────────────────────────────────────────────────────────────

export type JobName = keyof Jobs
export type JobArgs<K extends JobName> = Parameters<Jobs[K]['create']>
export type JobResult<K extends JobName> = ReturnType<Jobs[K]['extract']>

/** A running job: its eventual result, and a way to stop it early. */
export interface JobHandle<T> {
  result: Promise<T>
  /** Stop the job; `result` rejects with {@link JobCancelledError}. No-op once settled. */
  cancel(): void
}

/**
 * A job's progress: work units done of `total`, and the learner's progress-box text (VB6
 * `pctProgressWindow`; empty for jobs whose window shows its own).
 */
export type ProgressCallback = (completed: number, total: number, text: string) => void

/** Start a long-running engine job, reporting its progress. */
export function startJob<K extends JobName>(
  name: K,
  args: JobArgs<K>,
  onProgress?: ProgressCallback,
): JobHandle<JobResult<K>> {
  const id = nextId++
  const result = send<JobResult<K>>({ type: 'job', id, name, args }, { onProgress })
  return {
    result,
    cancel() {
      const live = liveEngine()
      const p = live.pending.get(id)
      if (!p) return
      live.pending.delete(id)
      live.worker.postMessage({ type: 'cancel', id } satisfies EngineRequest)
      p.reject(new JobCancelledError())
    },
  }
}
