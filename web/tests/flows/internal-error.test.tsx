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
import { loadExample, renderApp } from '../helpers'

/** Call `fn` and return the error it throws (fails the test if it does not throw). */
function thrownBy(fn: () => unknown): WasmError {
  try {
    fn()
  } catch (e) {
    expect(e).toBeInstanceOf(WasmError)
    return e as WasmError
  }
  throw new Error('expected the call to throw')
}

test('Rust OtError passes through with its code and message', async () => {
  await initWasm()
  const err = thrownBy(() => parse_tableau(''))
  expect(err.kind).toBe('ot')
  expect(err.code).toBe('tableau_too_short')
  expect(String(err)).toContain('at least 2 lines')
})

test('A Rust panic is reported as an internal error and the app keeps working', async () => {
  renderApp()
  await loadExample()

  const err = thrownBy(() => debug_panic())
  expect(err.kind).toBe('internal')
  expect(err.message).toContain(INTERNAL_ERROR_PREFIX)
  expect(err.message).toContain('debug_panic')

  // The banner shows the panic message, the module is re-created, and the tableau reloads.
  await expect.element(page.getByRole('alert')).toHaveTextContent('debug_panic')
  await expect.element(page.getByText('Tableau Analysis')).toBeVisible()
  await page.getByText('Run MaxEnt').click()
  await expect.element(page.getByRole('heading', { name: 'Constraint Weights' })).toBeVisible()

  // Direct calls work again on the fresh instance.
  await expect.poll(() => parse_tableau(TINY_EXAMPLE).constraint_count()).toBeGreaterThan(0)
})
