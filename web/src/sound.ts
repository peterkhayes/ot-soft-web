// App sounds (Web Audio). Silenced by visiting with `?mute`.

/** URL query parameter that silences app sounds, e.g. `?mute` (used by the web tests). */
export const MUTE_QUERY_PARAM = 'mute'

function isMuted(): boolean {
  return new URLSearchParams(window.location.search).has(MUTE_QUERY_PARAM)
}

/** Play a short two-tone chime via the Web Audio API, unless muted via `?mute`. */
export function playCompletionSound(): void {
  if (isMuted()) return
  try {
    const ctx = new AudioContext()
    const notes = [660, 880] // E5 → A5 ascending
    notes.forEach((freq, i) => {
      const osc = ctx.createOscillator()
      const gain = ctx.createGain()
      osc.type = 'sine'
      osc.frequency.value = freq
      gain.gain.setValueAtTime(0.15, ctx.currentTime)
      gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + i * 0.15 + 0.2)
      osc.connect(gain)
      gain.connect(ctx.destination)
      osc.start(ctx.currentTime + i * 0.15)
      osc.stop(ctx.currentTime + i * 0.15 + 0.2)
    })
  } catch {
    // AudioContext may not be available in all environments
  }
}
