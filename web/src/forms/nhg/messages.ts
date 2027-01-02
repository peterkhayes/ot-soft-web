/**
 * VB6 texts of the Noisy Harmonic Grammar window (`NoisyHarmonicGrammar.frm`), verbatim.
 * `path` arguments are files as shown to the user (`FilesFor<name>/<file>`).
 */

export const NO_PREVIOUS_WEIGHTS =
  "Sorry, I can't find the file that stores the weights from the previous run."

export const exponentialCaution = (upperPlasticityText: string) =>
  `Caution:  for Exponential Noisy Harmony Grammar, it may produce aberrant results to use an upper plasticity value as high as ${upperPlasticityText}. I suggest you terminate this run and enter a value no higher than 0.1, then click the Run button again.`

export const initialWeightsMissing = (path: string) =>
  `Sorry, I can't find the file containing your initial weights.  It is supposed to be at ${path}.  Click OK to continue.`

export const mostRecentWeightsMissing = (path: string) =>
  `Sorry, I can't find the file containing your most recent rankings.  It is supposed to be at ${path}.  Click OK to continue.`

export const BAD_APRIORI_GAP =
  'Please enter a valid number in the box labeled "Constraints ranked a priori must differ by"'

/** VB6 concatenates the pieces without spaces. */
export const customScheduleMissing = (path: string) =>
  `You've requested a custom learning schedule, but I can't find the file containing it.  It's supposed to be at${path}You can edit such a file by selecting this choice on the Learning Schedule menu.Click OK to return to the GLA screen.`

/** The schedule template `mnuEditFileWithCustomLearningSchedule_Click` writes (header has 3 columns). */
export const CUSTOM_SCHEDULE_TEMPLATE =
  'Trials\tPlastMark\tPlastFaith\n' +
  '15000\t2\t2\t2\t2\n' +
  '15000\t.2\t.2\t2\t2\n' +
  '15000\t.02\t.02\t2\t2\n' +
  '15000\t.002\t.002\t2\t2\n'
