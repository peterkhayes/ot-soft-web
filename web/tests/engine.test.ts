import { expect, test } from 'vitest'

import { TINY_EXAMPLE } from '../src/constants'
import { initWasm, JobCancelledError, parse_tableau, startJob } from '../src/wasm'

test('A cancelled job stops and the engine stays responsive', async () => {
  await initWasm()
  let progressReports = 0
  // Far longer than the test: it can only finish by being cancelled.
  const job = startJob('gla', [TINY_EXAMPLE, { cycles: 1_000_000_000 }], () => {
    progressReports += 1
  })
  await expect.poll(() => progressReports).toBeGreaterThan(0)

  // Calls are served between the job's time slices.
  expect((await parse_tableau(TINY_EXAMPLE)).forms.length).toBeGreaterThan(0)

  job.cancel()
  await expect(job.result).rejects.toBeInstanceOf(JobCancelledError)
})
