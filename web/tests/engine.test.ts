import { expect, test } from 'vitest'

import { TINY_EXAMPLE } from '../src/constants'
import {
  format_classical_output,
  initWasm,
  JobCancelledError,
  parse_tableau,
  startJob,
} from '../src/wasm'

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

/** `M-DD-YYYY, h:mm a.m.`, as reports (like VB6) print local time. */
function reportTimestamp(date: Date): string {
  const hours = date.getHours()
  const minutes = String(date.getMinutes()).padStart(2, '0')
  const dayOfMonth = String(date.getDate()).padStart(2, '0')
  const day = `${date.getMonth() + 1}-${dayOfMonth}-${date.getFullYear()}`
  return `${day}, ${hours % 12 || 12}:${minutes} ${hours < 12 ? 'a.m.' : 'p.m.'}`
}

test('Report timestamps are in local time', async () => {
  // vitest.config.ts sets a zone whose offset differs from UTC.
  expect(new Date().getTimezoneOffset()).toBe(-330)
  await initWasm()

  const before = reportTimestamp(new Date())
  const report = await format_classical_output(
    { algorithm: 'rcd', text: TINY_EXAMPLE, filename: 'tiny.txt', apriori: '' },
    {},
  )
  const after = reportTimestamp(new Date())

  const printed = /^\d+-\d+-\d{4}, \d+:\d\d [ap]\.m\.$/m.exec(report)?.[0]
  expect([before, after]).toContain(printed)
})
