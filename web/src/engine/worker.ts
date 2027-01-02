/**
 * The engine worker: the only place the Rust/WASM module is loaded.
 *
 * Serves one-shot `calls` and long-running `jobs` (see `calls.ts`, `jobs.ts`) over
 * `postMessage`, with plain data in both directions. A Rust panic traps the module, so the
 * worker reports it as a `panic` failure and the main thread replaces the worker.
 */
import init, { last_panic_message } from '../../pkg/ot_soft.js'
import { calls } from './calls.ts'
import { type ChunkedRunner, jobs } from './jobs.ts'
import {
  type EngineFailure,
  type EngineInit,
  type EngineRequest,
  type EngineResponse,
  OT_ERROR_NAME,
} from './types.ts'

/** Run a job for about this long before yielding to queued messages (cancel, other calls). */
const SLICE_MS = 50
/** Minimum time between progress reports. */
const PROGRESS_INTERVAL_MS = 100

// The project's TS lib is DOM, not WebWorker: describe the bits of the worker scope we use.
const scope = self as unknown as {
  postMessage(message: EngineResponse): void
  onmessage: ((event: MessageEvent<EngineInit | EngineRequest>) => void) | null
}

function post(response: EngineResponse) {
  scope.postMessage(response)
}

function toFailure(e: unknown): EngineFailure {
  if (e instanceof WebAssembly.RuntimeError) {
    let message: string
    try {
      message = last_panic_message() ?? 'no panic message captured'
    } catch {
      message = 'panic message unavailable'
    }
    return { kind: 'panic', message }
  }
  if (
    e instanceof Error &&
    e.name === OT_ERROR_NAME &&
    typeof (e as { code?: unknown }).code === 'string'
  ) {
    return { kind: 'ot', code: (e as Error & { code: string }).code, message: e.message }
  }
  return { kind: 'other', message: String(e) }
}

/** Ids of running jobs; a job stops at its next slice once its id is removed. */
const running = new Set<number>()

function yieldToMessages(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0))
}

type AnyJob = {
  chunkSize: number
  create(...args: unknown[]): ChunkedRunner
  extract(runner: ChunkedRunner, ...args: unknown[]): unknown
}

async function runJob(id: number, job: AnyJob, args: unknown[]) {
  const runner = job.create(...args)
  running.add(id)
  try {
    // Reported before the first slice too, as VB6 learners show their initial state.
    let lastProgress = -Infinity
    for (;;) {
      const sliceStart = performance.now()
      if (sliceStart - lastProgress > PROGRESS_INTERVAL_MS) {
        const [completed, total] = runner.progress()
        post({ type: 'progress', id, completed, total, text: runner.progress_text() })
        lastProgress = sliceStart
      }
      let done = false
      while (!done && performance.now() - sliceStart < SLICE_MS) {
        done = runner.run_chunk(job.chunkSize)
      }
      if (done) {
        post({ type: 'result', id, value: job.extract(runner, ...args) })
        return
      }
      await yieldToMessages()
      if (!running.has(id)) return
    }
  } finally {
    running.delete(id)
    runner.free()
  }
}

async function handle(request: EngineRequest) {
  switch (request.type) {
    case 'cancel':
      running.delete(request.id)
      return
    case 'call': {
      const fn = calls[request.name as keyof typeof calls] as (...args: unknown[]) => unknown
      post({ type: 'result', id: request.id, value: fn(...request.args) })
      return
    }
    case 'job':
      await runJob(request.id, jobs[request.name as keyof typeof jobs] as AnyJob, request.args)
      return
    default: {
      const unreachable: never = request
      throw new Error(`Unknown engine request: ${JSON.stringify(unreachable)}`)
    }
  }
}

let provideModule!: (module: WebAssembly.Module) => void
const ready = new Promise<WebAssembly.Module>((resolve) => {
  provideModule = resolve
}).then((module) => init({ module_or_path: module }))
ready.then(
  () => post({ type: 'ready' }),
  (e: unknown) => post({ type: 'init-failed', message: String(e) }),
)

// Attached synchronously so no message is dropped; requests wait for the module to load.
scope.onmessage = (event: MessageEvent<EngineInit | EngineRequest>) => {
  const request = event.data
  if (request.type === 'init') {
    provideModule(request.module)
    return
  }
  ready
    .then(() => handle(request))
    .catch((e: unknown) => {
      if (request.type !== 'cancel')
        post({ type: 'failure', id: request.id, failure: toFailure(e) })
    })
}
