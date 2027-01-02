/**
 * VB6 MsgBox texts of the main window (`Main.frm`, `APrioriRankings.bas`), verbatim.
 * `out` is the output folder as shown to the user (`FilesFor<name>/`).
 */

export const WHAT_IS_CLASSICAL_OT =
  'This choice covers Classical Optimality Theory, invented 1993 by Tesar and Smolensky. The ranking algorithm used is Recursive Constraint Demotion, invented 1993 by Tesar and Smolensky. This finds a feasible ranking for your constraints if one exists, detects redundant constraints, and can provide help in diagnosing failed constraint sets.References:  Tesar and Smolensky, http://ruccs.rutgers.edu/roa.html #2, 155, 156, etc.'

export const WHAT_IS_STOCHASTIC_OT =
  'Stochastic OT assigns ranking values to constraints, perturbs ranking values at random, sorts by ranking value, then picks winner as in Classical OT. References can be downloaded from:\n\nhttps://brucehayes.org/papers/BoersmaAndHayes2001GLA.pdf'

export const MAXENT_ARTICLE_URL = 'https://brucehayes.org/otsoft/pdf/goldwaterjohnson03.pdf'
export const WHAT_IS_MAXENT = `Maximum Entropy OT is a stochastic evolved version of OT. It assigns a weight to every constraint, and outputs a probability for each candidate.  Reference:  Goldwater and Johnson, ${MAXENT_ARTICLE_URL}\n\nIf you're connected to the Web, click Yes to read a tutorial article by Goldwater and Johnson, else No to return to the main OTSoft screen.`

export const NHG_ARTICLE_URL = 'https://brucehayes.org/otsoft/pdf/boersma-pater-2013.pdf'
export const WHAT_IS_NHG = `Noisy Harmonic Grammar is a stochastic evolved version of OT. It assigns a weight to every constraint, and outputs a probability for each candidate.  Reference:  Boersma and Pater, ${NHG_ARTICLE_URL}\n\nIf you're connected to the Web, click Yes to read this article, else No to return to the main OTSoft screen.`

/** Help ▸ View manual: VB6 opens its bundled PDF; the manual is on OTSoft's web page. */
export const MANUAL_URL = 'https://brucehayes.org/otsoft/'

export const NO_OUTPUT_YET =
  "I can't display an output.  I conjecture that this is because you haven't run the program yet.  Click on Rank or Factorial Typology first, then try View again."

export const cantFindFile = (path: string) =>
  `Sorry, I can't find the file ${path}.  Click OK to continue.`

export const cantFindHowIRanked = (path: string) =>
  `Sorry, I can't find your file ${path}.  Click OK to continue.`

export const NO_FULL_HISTORY =
  "I can't find the file needed to display how ranking worked.  Be sure that before you run the GLA, you selected Print File With History of All Actions from the Options menu of the GLA screen.\n\nClick OK to return to the main OTSoft screen."

export const NO_HASSE_DIAGRAM =
  "You haven't run a suitable ranking algorithm yet, so I can't show you a Hasse diagram.\n\nTo get a Hasse diagram, either \n\n   Run the Gradual Learning Algorithm on your file, or\n   Run any of the other ranking algorithms, checking Include Ranking Arguments first."

export const REPLOT_FIRST =
  "You've just edited the Hasse input file.  Please select the option Replot Hasse Diagram from the Hasse menu before inspecting your Hasse diagram.\n\nYou can view the old Hasse diagram anyway if you like simply by clicking View Hasse diagram again."

export const noHasseSource = (path: string) =>
  `I can't find the text file \n\n${path}\n\nthat underlies your Hasse diagram.  You may have to rank your constraints again in order to obtain this file.`

export const NO_APRIORI_FILE =
  'I can\'t use a priori rankings until you make a file that specifies them.  You can do this by selecting "Make a file for a priori rankings" from the "A priori rankings" menu.'

export const aprioriTemplatePrepared = (path: string) =>
  `Template for a priori rankings prepared. \n\nYou can find it at ${path}.\n\nAdd a priori rankings with a spreadsheet program, inserting any nonnull symbol to indicate that the column-label constraint must dominate the row-label constraint.\n\nClick Yes to edit this file with your spreadsheet, no to return to OTSoft.`

export const RESTORE_DEFAULTS = 'Are you sure you want to restore default settings?'

export const DUPLICATES_TITLE = 'OTSoft:  Problem with your input file'
