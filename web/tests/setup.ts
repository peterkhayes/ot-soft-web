// In Vitest browser mode setupFiles, lifecycle globals (beforeEach etc.) are
// injected automatically — do not import them from 'vitest'.
/// <reference types="vitest/globals" />
import { MUTE_QUERY_PARAM } from '../src/hooks/useChunkedRunner.ts'

beforeEach(() => {
  localStorage.clear()
  // Silence the completion chime during tests (same mechanism as visiting the app with `?mute`).
  const url = new URL(window.location.href)
  url.searchParams.set(MUTE_QUERY_PARAM, '')
  window.history.replaceState(null, '', url)
})
