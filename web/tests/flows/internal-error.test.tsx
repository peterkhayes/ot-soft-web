import { expect, test } from 'vitest'
import { page } from 'vitest/browser'

import { TINY_EXAMPLE } from '../../src/constants'
import {
  debug_panic,
  initWasm,
  INTERNAL_ERROR_PREFIX,
  parse_tableau,
  WasmError,
} from '../../src/wasm'
import { rankClassical, renderApp } from '../helpers'

/** Await `promise` and return the error it rejects with (fails the test if it resolves). */
async function rejectionOf(promise: Promise<unknown>): Promise<WasmError> {
  try {
    await promise
  } catch (e) {
    expect(e).toBeInstanceOf(WasmError)
    return e as WasmError
  }
  throw new Error('expected the call to reject')
}

test('Rust OtError passes through with its code and message', async () => {
  await initWasm()
  const err = await rejectionOf(parse_tableau(''))
  expect(err.kind).toBe('ot')
  expect(err.code).toBe('tableau_too_short')
  expect(String(err)).toContain('at least 2 lines')
})

test('A Rust panic is reported as an internal error and the app keeps working', async () => {
  await renderApp()

  const err = await rejectionOf(debug_panic())
  expect(err.kind).toBe('internal')
  expect(err.message).toContain(INTERNAL_ERROR_PREFIX)
  expect(err.message).toContain('debug_panic')

  // The banner shows the panic message, the worker is replaced, and ranking still works.
  await expect.element(page.getByRole('alert')).toHaveTextContent('debug_panic')
  await rankClassical()

  // Direct calls work on the fresh worker.
  expect((await parse_tableau(TINY_EXAMPLE)).constraints.length).toBeGreaterThan(0)
})
