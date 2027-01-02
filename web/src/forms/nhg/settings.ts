/**
 * What the VB6 `NoisyHarmonicGrammar` window remembers: its entries in
 * `OTSoftRememberUserChoices.txt` (persisted in the browser here), and state VB6 keeps for the
 * session even after the window closes. The settings it shares with the GLA window
 * (`gNumberOfDataPresentations`, plasticities, test trials, include tableaux, exact proportions)
 * live in `forms/gla/settings.ts`.
 */
import { nhgDefaults } from '../../wasmDefaults.ts'

/** The NHG entries of the settings file. */
export interface NhgSettings {
  /** `gNHGLateNoise` ("For NHG, add noise to candidates"); saved at Run. */
  lateNoise: boolean
  /** `gNHGNegativeWeightsOK`; saved at Run. */
  negativeWeightsOk: boolean
  /** `gNHGNoiseAppliesToTableauCells`; saved at Run. */
  noiseByCell: boolean
  /** `gNHGNoiseForZeroCells`; saved at Run. */
  noiseForZeroCells: boolean
  /** `gNHGNoiseIsAddedAfterMultiplication`; saved at Run. */
  postMultNoise: boolean
  /** `gExponentialNHG`; saved on click. */
  exponentialNhg: boolean
  /** `gResolveTiesBySkipping`; saved on click. */
  resolveTiesBySkipping: boolean
}

export const NHG_SETTINGS_STORAGE_KEY = 'otsoft:nhg-settings'

export function nhgSettingsDefaults(): NhgSettings {
  const d = nhgDefaults()
  return {
    lateNoise: d.lateNoise,
    negativeWeightsOk: d.negativeWeightsOk,
    noiseByCell: d.noiseByCell,
    noiseForZeroCells: d.noiseForZeroCells,
    postMultNoise: d.postMultNoise,
    exponentialNhg: d.exponentialNhg,
    resolveTiesBySkipping: d.resolveTiesBySkipping,
  }
}

export interface NhgSession {
  /**
   * `mblnUseCustomLearningSchedule`. Survives closing the window while the menu check resets,
   * so a reopened window can run a custom schedule with the item unchecked (VB6 quirk).
   */
  useCustomSchedule: boolean
  /**
   * `gDemiGaussianNHG`. VB6 saves it as "Demigaussian NHG" but looks for "demigaussiannhg"
   * when reading, so it is never restored at startup and lasts for the session only.
   */
  demiGaussians: boolean
}

const INITIAL_SESSION: NhgSession = { useCustomSchedule: false, demiGaussians: false }

let session: NhgSession = { ...INITIAL_SESSION }

export function nhgSession(): Readonly<NhgSession> {
  return session
}

export function updateNhgSession(change: Partial<NhgSession>) {
  session = { ...session, ...change }
}

/** Forget the session state (a fresh OTSoft session; for tests). */
export function resetNhgSession() {
  session = { ...INITIAL_SESSION }
}
