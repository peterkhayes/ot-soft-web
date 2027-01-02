/**
 * VB6 texts of the `GLA` window (`boersma.frm`, `APrioriRankings.bas`), verbatim. `path` is a
 * file in the output folder as shown to the user (`FilesFor<name>/<file>`).
 */

export const NO_PREVIOUS_RUN_FILE =
  "Sorry, I can't find the file that stores the ranking values from the previous run."

export const noModelParametersFile = (path: string) =>
  `Sorry, I can't find the file containing your initial rankings.  It is supposed to be at ${path}.  Click OK to continue.`

export const noMostRecentValuesFile = (path: string) =>
  `Sorry, I can't find the file containing your most recent rankings.  It is supposed to be at ${path}.  Click OK to continue.`

export const BAD_APRIORI_GAP =
  'Please enter a valid number in the box labeled "Constraints ranked a priori must differ by"'

/** `ReadAPrioriRankingsAsTable` without the file (the missing space is VB6's). */
export const NO_APRIORI_FILE_AT_RUN =
  "Error:  you're trying to do ranking or factorial typology without having first created a file of a priori rankings.\n\nTo create such a file, select from the A Priori Rankings menu the item Make a New File Formatted for Entering A Priori Rankingsand edit this file with a spreadsheet.  For now, I will proceed without a priori rankings."

/** VB6 concatenates the pieces without spaces. */
export const noCustomScheduleFile = (path: string) =>
  `You've requested a custom learning schedule, but I can't find the file containing it.  It's supposed to be at${path}You can edit such a file by selecting this choice on the Learning Schedule menu.Click OK to return to the GLA screen.`

/** What "Edit file with custom learning schedule" writes when there is no file yet. */
export const CUSTOM_SCHEDULE_TEMPLATE =
  'Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n' +
  '15000\t2\t2\t2\t2\n' +
  '15000\t.2\t.2\t2\t2\n' +
  '15000\t.02\t.02\t2\t2\n' +
  '15000\t.002\t.002\t2\t2\n'

// ─── Status labels ───────────────────────────────────────────────────────────

export const EXACT_PROPORTIONS_LABEL = 'Learning data presented to GLA in exact proportions'
export const CUSTOM_SCHEDULE_LABEL = 'Customized learning schedule in effect'
export const APRIORI_LABEL = 'A priori rankings in effect'

/** `lblCustomRank` captions, by what set them. */
export const CUSTOM_RANK_LABELS = {
  separate: 'Separate initial rankings for Markedness and Faithfulness',
  separateFromDialog: 'Separate initial rankings or weights for Markedness and Faithfulness',
  fullyCustomized: 'Using customized initial ranking values from file',
  editedForStochasticOT: (fileName: string) =>
    `Using customized initial ranking values from ${fileName}`,
  editedForMaxEnt: 'Using customized learning parameters from file',
  previousRun: 'Using result of previous run as initial ranking values',
} as const
