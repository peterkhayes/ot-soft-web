/**
 * Props shared by the windows the Rank button opens for the stochastic frameworks
 * (VB6 `GLA`, `NoisyHarmonicGrammar`, `MyMaxEnt`).
 */
import type { InputFile } from '../session/inputFile.ts'
import type { MainSettings } from './main/settings.ts'

export interface LearnerWindowProps {
  input: InputFile
  /** The main window's choices the learners read (axes, sorting, a priori menu item). */
  main: MainSettings
  /**
   * A run finished: the main window shows "I'm done." and emphasizes View Results. VB6 unloads
   * the learner window at that point, so the caller closes it.
   */
  onFinished: () => void
  /** "Exit to main screen" (or the window's close box). */
  onClose: () => void
  /**
   * The window's a priori menu item changed: VB6 mirrors it into the main window's "Rank
   * constraints constrained by a priori rankings".
   */
  onConstrainByAprioriChange: (on: boolean) => void
}

/** `GLA.Main(..., "StochasticOT" | "MaxEnt")`. */
export type GlaMode = 'stochastic' | 'maxent'

export interface GlaWindowProps extends LearnerWindowProps {
  mode: GlaMode
  /** MaxEnt ▸ Run the batch version of MaxEnt: VB6 unloads the GLA window and opens MyMaxEnt. */
  onOpenBatchMaxEnt: () => void
}
