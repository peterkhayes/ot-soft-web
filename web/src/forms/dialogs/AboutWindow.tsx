/** VB6 `frmAboutOTSoft`: the description text, Acknowledgments (a MsgBox) and Close. */
import './dialogs.css'

import { CommandButton } from '../../ui/controls.tsx'
import { useMsgBox } from '../../ui/msgBox.tsx'
import { Window } from '../../ui/Window.tsx'

const VERSION = '2.7'

/** VB6 `Label1` text (frmAboutOTSoft.frm 63-73). */
export const ABOUT_TEXT = `OTSoft is a freeware program for Windows, intended to facilitate research and training in Optimality Theory and similar frameworks descended from OT. OTSoft was programmed by Bruce Hayes of UCLA (bhayes@humnet.ucla.edu), with contributions from Bruce Tesar of Rutgers University, and Kie Zuraw of UCLA.

If you use OTSoft ${VERSION} in verifying a published analysis, you may cite it as follows:

Hayes, Bruce, Bruce Tesar, and Kie Zuraw (2013) "OTSoft ${VERSION}," software package, https://brucehayes.org/otsoft/.`

/** VB6 `cmdAcknowledgements_Click` MsgBox text (trailing space after "Thanks to" is original). */
export const ACKNOWLEDGMENTS_TEXT = `Thanks to 

   Bruce Tesar for programming Biased Constraint Demotion
   Kie Zuraw for many improvements to the GLA code and elsewhere
   Paul Boersma for Stochastic OT advice
   Gerhard Jäger for serial-MaxEnt advice
   Lukas Pietsch for useful ideas and improvements
   Taesun Moon for some clever debugging

and to all the users who have reported bugs or made suggestions concerning previous versions of OTSoft.`

export function AboutWindow({ onClose }: { onClose: () => void }) {
  const msgBox = useMsgBox()
  return (
    <Window
      title={`OTSoft ${VERSION}`}
      onClose={onClose}
      className="about-window"
      testId="about-window"
    >
      <p className="about-text">{ABOUT_TEXT}</p>
      <div className="about-buttons">
        <CommandButton
          caption="&Acknowledgments"
          onClick={() =>
            void msgBox(ACKNOWLEDGMENTS_TEXT, {
              icon: 'information',
              title: `OTSoft ${VERSION}`,
            })
          }
        />
        <CommandButton caption="&Close" onClick={onClose} />
      </div>
    </Window>
  )
}
