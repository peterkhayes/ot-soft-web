// In Vitest browser mode setupFiles, lifecycle globals (beforeEach etc.) are
// injected automatically — do not import them from 'vitest'.
/// <reference types="vitest/globals" />

// No audio in tests: playCompletionSound() catches this and stays silent.
// (Rewriting the URL to `?mute` was not reliable inside the Vitest browser runner.)
window.AudioContext = class {
  constructor() {
    throw new Error('AudioContext disabled in tests')
  }
} as unknown as typeof AudioContext

beforeEach(() => {
  localStorage.clear()
})
