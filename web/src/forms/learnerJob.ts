/**
 * Runs an engine job from a learner window's Run button, which VB6 turns into Cancel while
 * the learner runs. `run` is awaited, so a window can ask its MsgBox questions before the job and write its files after it, in VB6's order.
 */
import { useCallback, useEffect, useRef, useState } from 'react'

import { playCompletionSound } from '../sound.ts'
import {
  type JobArgs,
  JobCancelledError,
  type JobHandle,
  type JobName,
  type JobResult,
  startJob,
} from '../wasm.ts'

/** Only chime for runs that took long enough for the user to look away. */
const COMPLETION_SOUND_THRESHOLD_MS = 3_000

export interface JobProgress {
  completed: number
  total: number
  /** The progress box's text from the engine (VB6 `pctProgressWindow`; may be empty). */
  text: string
}

/** A finished job's result, or `cancelled` if `cancel` stopped it. Errors reject. */
export type JobOutcome<T> = { status: 'done'; result: T } | { status: 'cancelled' }

export function useLearnerJob() {
  const jobRef = useRef<JobHandle<unknown> | null>(null)
  /** Progress of the job in flight, or null when none is running. */
  const [progress, setProgress] = useState<JobProgress | null>(null)

  const cancel = useCallback(() => {
    jobRef.current?.cancel()
    jobRef.current = null
  }, [])

  // Closing the window stops its run (VB6 unloads the form).
  useEffect(() => cancel, [cancel])

  const run = useCallback(
    async <K extends JobName>(name: K, args: JobArgs<K>): Promise<JobOutcome<JobResult<K>>> => {
      cancel()
      const startTime = performance.now()
      setProgress({ completed: 0, total: 1, text: '' })
      const job = startJob(name, args, (completed, total, text) => {
        if (jobRef.current === job) setProgress({ completed, total, text })
      })
      jobRef.current = job
      try {
        const result = await job.result
        if (performance.now() - startTime > COMPLETION_SOUND_THRESHOLD_MS) playCompletionSound()
        return { status: 'done', result }
      } catch (err) {
        if (err instanceof JobCancelledError) return { status: 'cancelled' }
        throw err
      } finally {
        // A job cancelled by a newer run leaves that run's state alone.
        if (jobRef.current === job || jobRef.current === null) {
          jobRef.current = null
          setProgress(null)
        }
      }
    },
    [cancel],
  )

  return { run, cancel, progress, running: progress !== null }
}
