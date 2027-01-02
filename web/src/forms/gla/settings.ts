/**
 * What the VB6 `GLA` window remembers: settings saved in `OTSoftRememberUserChoices.txt`
 * (persisted in the browser here), and globals that last only for the session.
 */
import { glaDefaults } from '../../wasmDefaults.ts'

/** The GLA's entries in VB6 `OTSoftRememberUserChoices.txt`. */
export interface GlaSettings {
  /** `gNumberOfDataPresentations` ("Times to go through forms"). */
  cycles: number
  /** `gCoarsestPlastMark` ("Initial plasticity"), a `Single`. */
  initialPlasticity: number
  /** `gFinestPlastMark` ("Final plasticity"), a `Single`. */
  finalPlasticity: number
  /** `gCyclesToTest` ("Number of times to test grammar"). */
  testTrials: number
  /** `IncludeTableauxInGLAOutput`. */
  includeTableaux: boolean
  /** `gExactProportionsForGLAEtc`. */
  exactProportions: boolean
  /** `gMagriUpdateRuleInEffect`. */
  magriUpdateRule: boolean
}

export const GLA_SETTINGS_STORAGE_KEY = 'otsoft:gla-settings'

/** The values in the settings file VB6 OTSoft ships with. */
export function glaSettingsDefaults(): GlaSettings {
  const d = glaDefaults()
  return {
    cycles: 1_000_000,
    initialPlasticity: 0.01,
    finalPlasticity: 0.0001,
    testTrials: 100_000,
    includeTableaux: d.includeTableaux,
    exactProportions: d.exactProportions,
    magriUpdateRule: d.magriUpdateRule,
  }
}

/**
 * VB6 state that outlives the window until the page is reloaded: the globals behind
 * "Specify separate initial values…" (`blnCustomRankCreated`, `gCustomRankMark`,
 * `gCustomRankFaith`), and the form-module flag `mblnUseCustomLearningSchedule`, which VB6 keeps
 * after `Unload` and `GLA.Main` never resets.
 */
export interface GlaSession {
  customRankCreated: boolean
  customRankMark: number
  customRankFaith: number
  useCustomSchedule: boolean
}

const INITIAL_SESSION: GlaSession = {
  customRankCreated: false,
  customRankMark: 0,
  customRankFaith: 0,
  useCustomSchedule: false,
}

let session: GlaSession = { ...INITIAL_SESSION }

export function glaSession(): Readonly<GlaSession> {
  return session
}

export function updateGlaSession(change: Partial<GlaSession>) {
  session = { ...session, ...change }
}

/** Forget the session state (a fresh OTSoft session; for tests). */
export function resetGlaSession() {
  session = { ...INITIAL_SESSION }
}
