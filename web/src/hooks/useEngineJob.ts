import { useCallback, useEffect, useReducer, useRef } from 'react'

import { playCompletionSound } from '../sound.ts'
import { JobCancelledError, type JobHandle } from '../wasm.ts'

/** Only chime for runs that took long enough for the user to look away. */
const COMPLETION_SOUND_THRESHOLD_MS = 3_000

export type RunnerState<T> =
  | { status: 'idle' }
  | { status: 'running'; completed: number; total: number }
  | { status: 'done'; result: T }
  | { status: 'error'; error: string }

type Action<T> =
  | { type: 'start' }
  | { type: 'progress'; completed: number; total: number }
  | { type: 'done'; result: T }
  | { type: 'error'; error: string }
  | { type: 'reset' }

function reducer<T>(state: RunnerState<T>, action: Action<T>): RunnerState<T> {
  switch (action.type) {
    case 'start':
      return { status: 'running', completed: 0, total: 1 }
    case 'progress':
      if (state.status !== 'running') return state
      return { status: 'running', completed: action.completed, total: action.total }
    case 'done':
      return { status: 'done', result: action.result }
    case 'error':
      return { status: 'error', error: action.error }
    case 'reset':
      return { status: 'idle' }
    default: {
      const unreachable: never = action
      return unreachable
    }
  }
}

/** Starts a job (see `startJob` in `wasm.ts`), forwarding its progress. */
export type StartJob<R> = (onProgress: (completed: number, total: number) => void) => JobHandle<R>

/**
 * Run a long engine job in the worker, tracking its progress and result.
 *
 * Starting a run cancels the one in flight, as do `reset` and unmounting.
 *
 * @param start - Starts the job, e.g. `(onProgress) => startJob('maxent', [text, opts], onProgress)`.
 * @param onResult - Maps the job's plain-data result to the state to keep (may have side effects).
 */
export function useEngineJob<R, T>(
  start: StartJob<R>,
  onResult: (result: R) => T,
): { state: RunnerState<T>; run: () => void; reset: () => void } {
  const [state, dispatch] = useReducer(reducer<T>, { status: 'idle' })
  const jobRef = useRef<JobHandle<R> | null>(null)

  const cancel = useCallback(() => {
    jobRef.current?.cancel()
    jobRef.current = null
  }, [])

  useEffect(() => cancel, [cancel])

  const run = useCallback(() => {
    cancel()
    dispatch({ type: 'start' })
    const startTime = performance.now()
    const job = start((completed, total) => {
      if (jobRef.current === job) dispatch({ type: 'progress', completed, total })
    })
    jobRef.current = job
    job.result.then(
      (result) => {
        if (jobRef.current !== job) return
        jobRef.current = null
        if (performance.now() - startTime > COMPLETION_SOUND_THRESHOLD_MS) playCompletionSound()
        dispatch({ type: 'done', result: onResult(result) })
      },
      (e: unknown) => {
        if (e instanceof JobCancelledError || jobRef.current !== job) return
        jobRef.current = null
        dispatch({ type: 'error', error: String(e) })
      },
    )
  }, [start, onResult, cancel])

  const reset = useCallback(() => {
    cancel()
    dispatch({ type: 'reset' })
  }, [cancel])

  return { state, run, reset }
}
