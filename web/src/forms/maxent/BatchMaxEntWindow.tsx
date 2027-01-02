/**
 * VB6 `MyMaxEnt` form (`MyMaxEnt.frm`): batch MaxEnt, opened from the GLA window's MaxEnt ▸
 * "Run the batch version of MaxEnt".
 *
 * Left out: the debug MsgBox "Trying to print; mhtmfile is …" that VB6 shows on every run (a
 * developer leftover), and `<name>TabbedOutput.txt` / `<name>MostRecentWeights.txt`, which the
 * engine does not produce for batch MaxEnt.
 */
import './maxent.css'

import { useState } from 'react'

import { useLocalStorage } from '../../hooks/useLocalStorage.ts'
import { outputFileNames } from '../../session/inputFile.ts'
import { type OutputFile, useOutputFiles } from '../../session/outputFiles.tsx'
import { CommandButton, Frame, TextBox } from '../../ui/controls.tsx'
import type { Menu } from '../../ui/MenuBar.tsx'
import { useMsgBox } from '../../ui/msgBox.tsx'
import { Window } from '../../ui/Window.tsx'
import { format_maxent_output, type MaxEntOptionsInit } from '../../wasm.ts'
import { GLA_SETTINGS_STORAGE_KEY, type GlaSettings, glaSettingsDefaults } from '../gla/settings.ts'
import { useLearnerJob } from '../learnerJob.ts'
import type { LearnerWindowProps } from '../learnerWindows.ts'
import { MANUAL_URL } from '../main/messages.ts'
import { showWarnings } from '../main/runs.ts'
import { OVERFLOW_MESSAGE, toSingle, vbLong, vbStr, vbVal } from '../vbNumbers.ts'

const VERSION = '2.7'

const RUN_CAPTION = 'Run maxent'
/** The caption after a run is cancelled or fails (VB6 sets a different one). */
const RUN_AGAIN_CAPTION = '&Run Maxent'
const CANCEL_CAPTION = 'Cancel'

/** `.frm` texts; only the iterations box is remembered (`gNumberOfDataPresentations`). */
const DECIMAL_PLACES_TEXT = '3'
const WEIGHT_MINIMUM_TEXT = '0'
const WEIGHT_MAXIMUM_TEXT = '50'

/** The Gaussian prior VB6 has turned off, with no way to turn it on (`ObtainValuesFromInterface`). */
const PRIOR = { use_prior: false, sigma_squared: 1 } as const

const LEARNING = 'Learning...'
const LEARNING_CANCELLED = 'Learning Cancelled.'

const NO_MINIMUM = 'Please specify a minimum weight.  A typically-used value is zero.'
const NO_MAXIMUM = 'Please specify a maximum weight.  A typically-used value is 50.'

/** VB6 `Trim`: spaces only. */
const isBlank = (text: string) => text.replace(/ /g, '') === ''

export function BatchMaxEntWindow({ input, onFinished, onClose }: LearnerWindowProps) {
  const outputs = useOutputFiles()
  const msgBox = useMsgBox()
  const job = useLearnerJob()
  const names = outputFileNames(input.name)
  const [shared, setShared] = useLocalStorage<GlaSettings>(
    GLA_SETTINGS_STORAGE_KEY,
    glaSettingsDefaults(),
  )

  // Form_Load: the iterations box shows the GLA/NHG "times to go through forms" setting.
  const [precisionText, setPrecisionText] = useState(() => vbStr(shared.cycles))
  const [decimalPlacesText, setDecimalPlacesText] = useState(DECIMAL_PLACES_TEXT)
  const [minimumText, setMinimumText] = useState(WEIGHT_MINIMUM_TEXT)
  const [maximumText, setMaximumText] = useState(WEIGHT_MAXIMUM_TEXT)
  // Form_Load checks it whatever the setting; it has no effect (tableaux are always printed).
  const [includeTableaux, setIncludeTableaux] = useState(true)

  const [runCaption, setRunCaption] = useState(RUN_CAPTION)
  const [progressText, setProgressText] = useState('')

  /** VB6 `cmdRun_Click`. The Run button becomes Cancel while the learner runs. */
  async function handleRun() {
    // ObtainValuesFromInterface runs on every click, Cancel included.
    const iterations = vbLong(vbVal(precisionText))
    if (iterations === null) {
      await msgBox(OVERFLOW_MESSAGE, { icon: 'critical' })
      return
    }
    if (isBlank(minimumText)) {
      await msgBox(NO_MINIMUM, { icon: 'exclamation' })
      return
    }
    if (isBlank(maximumText)) {
      await msgBox(NO_MAXIMUM, { icon: 'exclamation' })
      return
    }
    setShared({ cycles: iterations })

    if (job.running) {
      job.cancel()
      return
    }

    setRunCaption(CANCEL_CAPTION)
    setProgressText(LEARNING)
    const opts: MaxEntOptionsInit = {
      // A negative count runs no iterations in VB6.
      iterations: Math.max(0, iterations),
      weight_min: toSingle(vbVal(minimumText)),
      weight_max: toSingle(vbVal(maximumText)),
      ...PRIOR,
      // Both history items are always checked: their Click handlers are misnamed.
      generate_history: true,
      generate_output_prob_history: true,
      sort_by_weight: false,
      decimal_places_text: decimalPlacesText,
    }

    let draft: string
    let outcome
    try {
      outcome = await job.run('maxent', [input.text, opts])
      draft =
        outcome.status === 'done' ? await format_maxent_output(input.text, input.name, opts) : ''
    } catch (err) {
      setProgressText('')
      setRunCaption(RUN_AGAIN_CAPTION)
      await msgBox(String(err), { icon: 'critical' })
      return
    }
    setRunCaption(RUN_AGAIN_CAPTION)
    if (outcome.status === 'cancelled') {
      setProgressText(LEARNING_CANCELLED)
      return
    }

    const { result } = outcome
    // VB6 rewrites ResultsFor<name>.htm; the engine has no HTML report for MaxEnt.
    outputs.remove([names.html])
    const files: OutputFile[] = [{ name: names.draft, text: draft }]
    if (result.history !== undefined)
      files.push({ name: names.historyOfWeights, text: result.history })
    if (result.outputProbHistory !== undefined)
      files.push({ name: names.historyOfOutputProbabilities, text: result.outputProbHistory })
    outputs.write(files)
    await showWarnings(msgBox, result.warnings, [])
    onFinished()
  }

  const noop = () => {}
  const menus: Menu[] = [
    {
      caption: 'Options',
      items: [
        {
          caption: 'Include tableaux',
          checked: includeTableaux,
          onClick: () => {
            setIncludeTableaux(!includeTableaux)
            setShared({ includeTableaux: !includeTableaux })
          },
        },
        // VB6 names their handlers `mnuWeightHistory_Click` / `mnuOutputHistory_Click`, so
        // clicking does nothing and they stay checked.
        { caption: 'Generate file with history of weights', checked: true, onClick: noop },
        {
          caption: 'Generate file with history of output probabilities',
          checked: true,
          onClick: noop,
        },
      ],
    },
    {
      caption: 'Factorial typology',
      enabled: false,
      visible: false,
      items: [{ caption: 'Explore factorial typology through sampling', enabled: false }],
    },
    {
      caption: 'Help',
      items: [
        {
          caption: 'View manual as pdf',
          onClick: () => globalThis.open(MANUAL_URL, '_blank', 'noopener'),
        },
      ],
    },
  ]

  const progress = job.progress
  return (
    <Window
      title={`OTSoft ${VERSION} - MaxEnt - ${input.name}`}
      menus={menus}
      onClose={onClose}
      className="form-window maxent-window"
      testId="batch-maxent-window"
    >
      <div className="maxent-grid">
        <div className="maxent-controls">
          <CommandButton
            caption={runCaption}
            className="maxent-button"
            onClick={() => void handleRun()}
          />
          <CommandButton
            caption="Exit to main screen"
            className="maxent-button"
            onClick={onClose}
          />
          <TextBox
            className="maxent-iterations"
            label="Number of iteration: more is more accurate"
            value={precisionText}
            onChange={setPrecisionText}
          />
          <TextBox
            label="Report results to this many decimal places (blank = full report)"
            value={decimalPlacesText}
            onChange={setDecimalPlacesText}
          />
          <Frame caption="Limitations on weights">
            <TextBox label="Minimum" value={minimumText} onChange={setMinimumText} />
            <TextBox label="Maximum" value={maximumText} onChange={setMaximumText} />
          </Frame>
        </div>
        <div className="form-progress maxent-progress" role="status" data-testid="maxent-progress">
          {/* VB6 `MaxEntReportProgress` (formatted in Rust); "Learning..." until its first report. */}
          {progress?.text || progressText}
          {progress !== null && (
            <progress
              className="progress-bar"
              value={progress.completed}
              max={Math.max(progress.total, 1)}
            />
          )}
        </div>
      </div>
    </Window>
  )
}
