/**
 * The VB6 main window (`Form1`, `Main.frm`): the Rank and Factorial Typology buttons, the
 * framework and option frames, the progress window, the drop box, View Results, and the menus.
 *
 * Web counterparts of Windows-only behavior:
 * - Output files go to an in-memory `FilesFor<name>` folder (`useOutputFiles`), downloadable.
 * - Files VB6 opens in Notepad/Excel open in a `FileEditorWindow`.
 * - File ▸ Open and the drop box take a file from the user's computer.
 * Items with no browser counterpart (Exit, MS Word printing, auxiliary software locations,
 * temporary and debugging files) are left out.
 */
import { useRef, useState } from 'react'

import { useLocalStorage } from '../../hooks/useLocalStorage.ts'
import type { InputFile } from '../../session/inputFile.ts'
import { outputFileNames, outputPath } from '../../session/inputFile.ts'
import { useOutputFiles } from '../../session/outputFiles.tsx'
import { captionText } from '../../ui/caption.tsx'
import { CheckBox, CommandButton, Frame, OptionButton } from '../../ui/controls.tsx'
import type { Menu } from '../../ui/MenuBar.tsx'
import { SEPARATOR } from '../../ui/MenuBar.tsx'
import { useMsgBox } from '../../ui/msgBox.tsx'
import { WindowFrame } from '../../ui/Window.tsx'
import { AxisMode } from '../../wasm.ts'
import { makeOrEditAprioriFile } from '../aprioriFile.ts'
import { AboutWindow } from '../dialogs/AboutWindow.tsx'
import { DraftPrintWindow } from '../dialogs/DraftPrintWindow.tsx'
import { HasseWindow } from '../dialogs/HasseWindow.tsx'
import { FileEditorWindow, type FileEditorWindowProps } from '../FileEditorWindow.tsx'
import { GlaWindow } from '../gla/GlaWindow.tsx'
import type { GlaMode, LearnerWindowProps } from '../learnerWindows.ts'
import { BatchMaxEntWindow } from '../maxent/BatchMaxEntWindow.tsx'
import { NhgWindow } from '../nhg/NhgWindow.tsx'
import { ResultsViewer } from '../ResultsViewer.tsx'
import * as msg from './messages.ts'
import { rankClassical, type RunContext, runFactorialTypology } from './runs.ts'
import {
  type Framework,
  mainDefaults,
  type MainSettings,
  rankCaptionFor,
  SETTINGS_STORAGE_KEY,
  type ViewChoice,
} from './settings.ts'

const VERSION = '2.7'
const INITIAL_PROGRESS = '(This window will show progress while the program runs.)'

/** A window opened over the main window (VB6 shows each form on its own). */
type OpenWindow =
  | { kind: 'gla'; mode: GlaMode }
  | { kind: 'nhg' }
  | { kind: 'batchMaxEnt' }
  | { kind: 'hasse'; dot: string }
  | { kind: 'editor'; props: Omit<FileEditorWindowProps, 'onClose'> }
  | { kind: 'about' }
  | { kind: 'draftPrint' }

interface MainWindowProps {
  input: InputFile
  recentFiles: InputFile[]
  /** A file chosen with File ▸ Open or dropped on the window. */
  onOpenFile: (file: File) => void
  onOpenRecent: (file: InputFile) => void
  /** Edit ▸ Edit the input file: replace the input's text; resolves false if it would not parse. */
  onEditInput: (text: string) => Promise<boolean>
}

const FRAMEWORKS: { framework: Framework; caption: string; whatIsIt: string }[] = [
  { framework: 'classical', caption: 'Classical OT', whatIsIt: 'classical' },
  { framework: 'maxent', caption: 'Maximum Entropy', whatIsIt: 'maxent' },
  { framework: 'nhg', caption: 'Noisy Harmonic Grammar', whatIsIt: 'nhg' },
  { framework: 'stochastic', caption: 'Stochastic OT', whatIsIt: 'stochastic' },
]

const FRAMEWORK_TOOLTIP = 'See What is it?, on the right, for details of this algorithm.'

const AXIS_OPTIONS: { mode: AxisMode; caption: string }[] = [
  { mode: AxisMode.SwitchAll, caption: 'Switch axes for all tableaux ' },
  { mode: AxisMode.SwitchWhereNeeded, caption: 'Switch axes where needed' },
  { mode: AxisMode.NeverSwitch, caption: 'Never switch axes' },
]

export function MainWindow({
  input,
  recentFiles,
  onOpenFile,
  onOpenRecent,
  onEditInput,
}: MainWindowProps) {
  const [settings, setSettings] = useLocalStorage<MainSettings>(
    SETTINGS_STORAGE_KEY,
    mainDefaults(),
  )
  const outputs = useOutputFiles()
  const msgBox = useMsgBox()
  const names = outputFileNames(input.name)

  const [rankCaption, setRankCaption] = useState(`Rank ${input.name}`)
  const [progress, setProgress] = useState(INITIAL_PROGRESS)
  const [progressBar, setProgressBar] = useState<{ completed: number; total: number } | null>(null)
  const [busy, setBusy] = useState(false)
  /** View Results drawn bold after a run (VB6 FontBold + Default). */
  const [viewEmphasis, setViewEmphasis] = useState(false)
  /** The internal viewer's file (VB6 `txtViewOutput` visible), or null for the controls. */
  const [viewerFile, setViewerFile] = useState<string | null>(null)
  /** A Priori ▸ "Use strata obtained in ranking…" (VB6 never turns it off). */
  const [strataToApriori, setStrataToApriori] = useState(false)
  /** The Hasse source was edited since the last replot (VB6 `ReplotFirst`). */
  const [replotFirst, setReplotFirst] = useState(false)
  const [window, setWindow] = useState<OpenWindow | null>(null)
  const [dragging, setDragging] = useState(false)
  const fileInputRef = useRef<HTMLInputElement>(null)

  const set = (update: Partial<MainSettings>) => setSettings(update)
  const runContext = (): RunContext => ({ input, settings, outputs, msgBox })
  const closeWindow = () => setWindow(null)
  const openEditor = (props: Omit<FileEditorWindowProps, 'onClose'>) =>
    setWindow({ kind: 'editor', props })

  /** The end of a run (VB6: "I'm done.", View Results bold). */
  function finishRun(resetRankCaption: boolean) {
    setProgress("I'm done.")
    setProgressBar(null)
    setViewEmphasis(true)
    if (resetRankCaption) setRankCaption(`Rank ${input.name}`)
  }

  function reportError(err: unknown) {
    setProgress('')
    setProgressBar(null)
    void msgBox(String(err), { icon: 'critical' })
  }

  // ─── Rank and Factorial Typology ─────────────────────────────────────────

  async function handleRank() {
    setViewerFile(null)
    switch (settings.framework) {
      case 'stochastic':
        setWindow({ kind: 'gla', mode: 'stochastic' })
        return
      case 'maxent':
        setWindow({ kind: 'gla', mode: 'maxent' })
        return
      case 'nhg':
        setWindow({ kind: 'nhg' })
        return
      case 'classical':
        break
      default: {
        const unreachable: never = settings.framework
        return unreachable
      }
    }
    setBusy(true)
    try {
      if (await rankClassical(runContext(), strataToApriori)) finishRun(true)
    } catch (err) {
      reportError(err)
    } finally {
      setBusy(false)
    }
  }

  async function handleFactorialTypology() {
    setViewerFile(null)
    setBusy(true)
    setProgress('Working...')
    try {
      const ran = await runFactorialTypology(runContext(), (completed, total) =>
        setProgressBar({ completed, total }),
      )
      if (ran) finishRun(false)
      else setProgress('')
    } catch (err) {
      reportError(err)
    } finally {
      setBusy(false)
      setProgressBar(null)
    }
  }

  // ─── Viewing results ─────────────────────────────────────────────────────

  /** VB6 `cmdViewResults_Click`, following the View menu's choice. */
  async function viewResults(choice: ViewChoice = settings.viewChoice) {
    if (!outputs.get(names.draft)) {
      await msgBox(msg.NO_OUTPUT_YET, { icon: 'exclamation' })
      return
    }
    setProgress('')
    setViewEmphasis(false)
    switch (choice) {
      case 'internal':
        setViewerFile(names.draft)
        return
      case 'wordProcessor':
        await outputs.download(names.draft)
        return
      case 'webPage': {
        const page = outputs.get(names.html)
        if (!page) {
          await msgBox(msg.cantFindFile(outputPath(input.name, names.html)))
          return
        }
        const url = URL.createObjectURL(new Blob([page.text], { type: 'text/html' }))
        globalThis.open(url, '_blank', 'noopener')
        setTimeout(() => URL.revokeObjectURL(url), 60_000)
        return
      }
      default: {
        const unreachable: never = choice
        return unreachable
      }
    }
  }

  function chooseView(choice: ViewChoice) {
    set({ viewChoice: choice })
    if (choice === 'internal') setViewerFile(null)
    void viewResults(choice)
  }

  async function showHowRankingWasDone() {
    if (settings.framework === 'stochastic') {
      // VB6 opens FullHistory.txt in Excel.
      if (outputs.get(names.fullHistory)) await outputs.download(names.fullHistory)
      else await msgBox(msg.NO_FULL_HISTORY, { icon: 'exclamation' })
      return
    }
    setProgress('')
    if (outputs.get(names.howIRanked)) setViewerFile(names.howIRanked)
    else
      await msgBox(msg.cantFindHowIRanked(outputPath(input.name, names.howIRanked)), {
        icon: 'exclamation',
      })
  }

  // ─── Hasse ───────────────────────────────────────────────────────────────

  async function viewHasse() {
    if (replotFirst) {
      setReplotFirst(false)
      await msgBox(msg.REPLOT_FIRST, { icon: 'exclamation' })
      return
    }
    const source = outputs.get(names.hasse)
    if (!source) {
      await msgBox(msg.NO_HASSE_DIAGRAM, { icon: 'exclamation' })
      return
    }
    setWindow({ kind: 'hasse', dot: source.text })
  }

  async function editHasseSource() {
    const source = outputs.get(names.hasse)
    if (!source) {
      await msgBox(msg.noHasseSource(outputPath(input.name, names.hasse)), { icon: 'exclamation' })
      return
    }
    openEditor({
      fileName: names.hasse,
      initialText: source.text,
      onSave: (text) => {
        outputs.write([{ name: names.hasse, text }])
        setReplotFirst(true)
      },
    })
  }

  // ─── A priori rankings ───────────────────────────────────────────────────

  async function toggleConstrainByApriori() {
    if (settings.constrainByApriori) {
      set({ constrainByApriori: false })
    } else if (!outputs.get(names.apriori)) {
      await msgBox(msg.NO_APRIORI_FILE, { icon: 'exclamation' })
    } else {
      set({ constrainByApriori: true })
      setProgress('A priori rankings in effect')
    }
  }

  async function makeOrEditApriori() {
    await makeOrEditAprioriFile({ input, outputs, msgBox, openEditor, onProgress: setProgress })
    set({ constrainByApriori: true })
  }

  // ─── Other menu actions ──────────────────────────────────────────────────

  async function whatIsIt(framework: Framework) {
    switch (framework) {
      case 'classical':
        await msgBox(msg.WHAT_IS_CLASSICAL_OT)
        return
      case 'stochastic':
        await msgBox(msg.WHAT_IS_STOCHASTIC_OT)
        return
      case 'maxent':
        if ((await msgBox(msg.WHAT_IS_MAXENT, { buttons: 'yesNo', icon: 'information' })) === 'yes')
          globalThis.open(msg.MAXENT_ARTICLE_URL, '_blank', 'noopener')
        return
      case 'nhg':
        if ((await msgBox(msg.WHAT_IS_NHG, { buttons: 'yesNo', icon: 'information' })) === 'yes')
          globalThis.open(msg.NHG_ARTICLE_URL, '_blank', 'noopener')
        return
      default: {
        const unreachable: never = framework
        return unreachable
      }
    }
  }

  async function restoreDefaults() {
    const answer = await msgBox(msg.RESTORE_DEFAULTS, { buttons: 'yesNo', icon: 'exclamation' })
    if (answer === 'yes') setSettings(mainDefaults())
  }

  function editInputFile() {
    openEditor({
      fileName: input.name,
      initialText: input.text,
      onSave: (text) => void onEditInput(text),
    })
  }

  function selectFramework(framework: Framework) {
    set({ framework })
    setRankCaption(rankCaptionFor(framework, input.name))
  }

  function toggleFtRankings() {
    const on = !settings.ftIncludeRankings
    // Unchecking rankings also unchecks tableaux (`Main.frm:1249`).
    set(on ? { ftIncludeRankings: true } : { ftIncludeRankings: false, ftIncludeTableaux: false })
  }

  function toggleFtTableaux() {
    const on = !settings.ftIncludeTableaux
    // Checking tableaux also checks rankings.
    set(on ? { ftIncludeTableaux: true, ftIncludeRankings: true } : { ftIncludeTableaux: false })
  }

  function viewSideFile(name: string) {
    // VB6 opens the file in Notepad, silently doing nothing if it is missing.
    if (outputs.get(name)) setViewerFile(name)
  }

  // ─── Menus ───────────────────────────────────────────────────────────────

  const menus: Menu[] = [
    {
      caption: '&File',
      items: [
        { caption: '&Open', onClick: () => fileInputRef.current?.click() },
        { caption: 'Save as .&txt file', enabled: false },
        { caption: 'Save as &Praat file', enabled: false },
        { caption: 'Save as &R file (logistic regression)', enabled: false },
        SEPARATOR,
        {
          caption: 'Open &recent',
          items: recentFiles.map((file, i) => ({
            caption: `&${i + 1} ${file.name}`,
            onClick: () => onOpenRecent(file),
          })),
          enabled: recentFiles.length > 0,
        },
      ],
    },
    {
      caption: '&Edit',
      items: [{ caption: `Edit the input file ${input.name}`, onClick: editInputFile }],
    },
    {
      caption: '&View',
      items: [
        {
          caption: '&View result in OTSoft',
          checked: settings.viewChoice === 'internal',
          onClick: () => chooseView('internal'),
        },
        {
          caption: 'View with your &word processor',
          checked: settings.viewChoice === 'wordProcessor',
          onClick: () => chooseView('wordProcessor'),
        },
        {
          caption: 'View result as web &page',
          checked: settings.viewChoice === 'webPage',
          onClick: () => chooseView('webPage'),
        },
        SEPARATOR,
        { caption: 'View &Hasse diagram of rankings', onClick: () => void viewHasse() },
        { caption: 'Show &how ranking was done', onClick: () => void showHowRankingWasDone() },
      ],
    },
    {
      caption: '&Print',
      items: [
        {
          caption: 'Draft print (Microsoft Word not needed)',
          onClick: () => setWindow({ kind: 'draftPrint' }),
        },
      ],
    },
    {
      caption: '&Factorial Typology',
      items: [
        {
          caption: 'Include &rankings in results',
          checked: settings.ftIncludeRankings,
          onClick: toggleFtRankings,
        },
        {
          caption: 'Include tableaux in results',
          checked: settings.ftIncludeTableaux,
          onClick: toggleFtTableaux,
        },
        {
          caption: 'Generate compact factorial typology summary file',
          checked: settings.ftSumFile,
          onClick: () => set({ ftSumFile: !settings.ftSumFile }),
        },
        {
          caption: 'Compact file collapsing neutralized outputs',
          checked: settings.ftCompactFile,
          onClick: () => set({ ftCompactFile: !settings.ftCompactFile }),
        },
        // VB6 bug reproduced: the separator follows the last of the two options toggled, so
        // "summary on, compact off" hides it (`Main.frm:1280-1308`).
        { ...SEPARATOR, visible: settings.ftCompactFile },
        {
          caption: 'View compact factorial typology summary file',
          visible: settings.ftSumFile,
          onClick: () => viewSideFile(names.ftSum),
        },
        {
          caption: 'View compact file collapsing neutralized outputs',
          visible: settings.ftCompactFile,
          onClick: () => viewSideFile(names.compactSum),
        },
      ],
    },
    {
      caption: '&A Priori Rankings',
      items: [
        {
          caption: 'Rank constraints constrained by a priori rankings',
          checked: settings.constrainByApriori,
          onClick: () => void toggleConstrainByApriori(),
        },
        SEPARATOR,
        {
          caption: 'Make or edit a file containing a priori rankings',
          onClick: () => void makeOrEditApriori(),
        },
        {
          caption: 'Use strata obtained in ranking to construct a priori ranking file',
          onClick: () => setStrataToApriori(true),
        },
      ],
    },
    {
      caption: '&Hasse',
      items: [
        { caption: 'View Hasse diagram', onClick: () => void viewHasse() },
        SEPARATOR,
        {
          caption: 'Edit the source file underlying Hasse diagram',
          onClick: () => void editHasseSource(),
        },
        {
          caption: 'Replot Hasse diagram from altered source file',
          onClick: () => setReplotFirst(false),
        },
      ],
    },
    {
      caption: '&Options',
      items: [
        {
          caption: 'On ranking, save copy of input file, &sorted by rank',
          checked: settings.saveSortedCopy,
          onClick: () => set({ saveSortedCopy: !settings.saveSortedCopy }),
        },
        {
          caption: 'Use the Low Faithfulness version of RCD',
          checked: settings.lowFaithfulness,
          onClick: () =>
            set(
              settings.lowFaithfulness
                ? { lowFaithfulness: false }
                : { lowFaithfulness: true, biasedConstraintDemotion: false },
            ),
        },
        {
          caption: 'Use Biased Constraint Demotion',
          checked: settings.biasedConstraintDemotion,
          onClick: () =>
            set(
              settings.biasedConstraintDemotion
                ? { biasedConstraintDemotion: false }
                : { biasedConstraintDemotion: true, lowFaithfulness: false },
            ),
        },
        {
          caption: 'BCD favors specific Faithfulness constraints',
          visible: false,
          checked: settings.specificBcd,
          onClick: () => set({ specificBcd: !settings.specificBcd }),
        },
        {
          caption: 'Sort candidates in tableaux by harmony',
          checked: settings.sortByHarmony,
          onClick: () => set({ sortByHarmony: !settings.sortByHarmony }),
        },
        { caption: 'Restore &default settings', onClick: () => void restoreDefaults() },
      ],
    },
    {
      caption: '&HTML',
      items: [{ caption: '&Options for HTML output', enabled: false }],
    },
    {
      caption: 'Hel&p',
      items: [
        {
          caption: 'View manual as Adobe PDF file',
          onClick: () => globalThis.open(msg.MANUAL_URL, '_blank', 'noopener'),
        },
        SEPARATOR,
        { caption: '&About OTSoft', onClick: () => setWindow({ kind: 'about' }) },
      ],
    },
    {
      caption: '&Return to main menu',
      visible: viewerFile !== null,
      onClick: () => setViewerFile(null),
    },
  ]

  /** What every learner window (GLA, NHG, batch MaxEnt) gets from the main window. */
  const learnerProps: LearnerWindowProps = {
    input,
    main: settings,
    onFinished: () => {
      closeWindow()
      finishRun(false)
    },
    onClose: closeWindow,
    onConstrainByAprioriChange: (on) => set({ constrainByApriori: on }),
  }

  // ─── Layout ──────────────────────────────────────────────────────────────

  function handleDrop(e: React.DragEvent) {
    e.preventDefault()
    setDragging(false)
    const file = e.dataTransfer.files?.[0]
    if (file) onOpenFile(file)
  }

  return (
    <div
      className="main-window"
      onDragOver={(e) => {
        e.preventDefault()
        setDragging(true)
      }}
      onDragLeave={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget as Node | null)) setDragging(false)
      }}
      onDrop={handleDrop}
    >
      <WindowFrame title={`OTSoft ${VERSION} - ${input.name}`} menus={menus}>
        <input
          ref={fileInputRef}
          type="file"
          accept=".txt,text/plain"
          className="visually-hidden"
          tabIndex={-1}
          data-testid="file-input"
          onChange={(e) => {
            const file = e.target.files?.[0]
            if (file) onOpenFile(file)
            e.target.value = ''
          }}
        />
        {viewerFile !== null ? (
          <ResultsViewer fileName={viewerFile} />
        ) : (
          <>
            <div className="main-grid">
              <div className="main-run">
                <p className="main-run-label">
                  The &quot;run&quot; button. Pick a framework then click here:
                </p>
                <CommandButton
                  caption={rankCaption}
                  className="rank-button"
                  title="Rank constraints using the algorithm selected below"
                  disabled={busy}
                  onClick={() => void handleRank()}
                >
                  {captionText(rankCaption)}
                </CommandButton>
                <Frame caption="Choose framework">
                  {FRAMEWORKS.map(({ framework, caption }) => (
                    <div className="framework-row" key={framework}>
                      <OptionButton
                        caption={caption}
                        name="framework"
                        checked={settings.framework === framework}
                        onSelect={() => selectFramework(framework)}
                        title={framework === 'nhg' ? undefined : FRAMEWORK_TOOLTIP}
                      />
                      <CommandButton
                        caption="What is it?"
                        className="what-is-it"
                        aria-label={`What is it? (${caption})`}
                        onClick={() => void whatIsIt(framework)}
                      >
                        What is it?
                      </CommandButton>
                    </div>
                  ))}
                </Frame>
              </div>

              <div className="progress-window" role="status" data-testid="progress-window">
                {progress}
                {progressBar && (
                  <progress
                    className="progress-bar"
                    value={progressBar.completed}
                    max={Math.max(progressBar.total, 1)}
                  />
                )}
              </div>

              <CommandButton
                caption={`Factorial typology for ${input.name}`}
                className="factype-button"
                title="Compute the factorial typology of your constraint set"
                disabled={busy}
                onClick={() => void handleFactorialTypology()}
              >
                {`Factorial typology for ${input.name}`}
              </CommandButton>

              <Frame caption="Ranking argumentation" className="main-arguments">
                <CheckBox
                  caption="Include ranking arguments"
                  checked={settings.includeFred}
                  onChange={(includeFred) => set({ includeFred })}
                />
                {settings.includeFred && (
                  <>
                    <CheckBox
                      caption="Use Most Informative Basis"
                      checked={settings.useMib}
                      onChange={(useMib) => set({ useMib })}
                    />
                    <CheckBox
                      caption="Show details of argumentation"
                      checked={settings.showDetails}
                      onChange={(showDetails) => set({ showDetails })}
                    />
                    <CheckBox
                      caption="Include illustrative minitableaux"
                      checked={settings.includeMiniTableaux}
                      onChange={(includeMiniTableaux) => set({ includeMiniTableaux })}
                    />
                  </>
                )}
              </Frame>

              <CheckBox
                caption="Diagnostics if ranking fails"
                className="main-diagnostics"
                title="OTSoft will print out various diagnostics to help you figure out what is wrong with your constraints or entered violations"
                checked={settings.diagnostics}
                onChange={(diagnostics) => set({ diagnostics })}
              />

              <Frame caption="Options for crowded tableaux" className="main-crowded">
                {AXIS_OPTIONS.map(({ mode, caption }) => (
                  <OptionButton
                    key={mode}
                    caption={caption}
                    name="axis-mode"
                    checked={settings.axisMode === mode}
                    onSelect={() => set({ axisMode: mode })}
                  />
                ))}
              </Frame>
            </div>

            <p className="drop-label">To work with a different file, drag it into this box:</p>
            <button
              type="button"
              className={`drop-box${dragging ? ' drop-box--active' : ''}`}
              onClick={() => fileInputRef.current?.click()}
            >
              <span>{input.name}</span>
              <span className="label-note">(or click here to choose a file)</span>
            </button>
          </>
        )}

        <CommandButton
          caption="View Results"
          className="wide-button"
          isDefault={viewEmphasis}
          title="View the results; see View menu above for details."
          onClick={() => void viewResults()}
        />
      </WindowFrame>

      {window?.kind === 'gla' && (
        <GlaWindow
          {...learnerProps}
          mode={window.mode}
          onOpenBatchMaxEnt={() => setWindow({ kind: 'batchMaxEnt' })}
        />
      )}
      {window?.kind === 'nhg' && <NhgWindow {...learnerProps} />}
      {window?.kind === 'batchMaxEnt' && <BatchMaxEntWindow {...learnerProps} />}
      {window?.kind === 'hasse' && (
        <HasseWindow
          dot={window.dot}
          imageName={names.hasse.replace(/\.txt$/, '')}
          onClose={closeWindow}
        />
      )}
      {window?.kind === 'editor' && <FileEditorWindow {...window.props} onClose={closeWindow} />}
      {window?.kind === 'about' && <AboutWindow onClose={closeWindow} />}
      {window?.kind === 'draftPrint' && (
        <DraftPrintWindow
          draftText={outputs.get(names.draft)?.text}
          fileName={names.draft}
          onClose={closeWindow}
        />
      )}
    </div>
  )
}
