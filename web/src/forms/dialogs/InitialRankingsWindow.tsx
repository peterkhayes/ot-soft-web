/**
 * VB6 `frmInitialRankings` ("Customize Initial Rankings or Weights"), opened by the GLA and NHG
 * windows' "Specify separate initial values for Markedness and Faithfulness". It has no close
 * box: only OK and Cancel (Escape) leave it.
 */
import { useState } from 'react'

import { CommandButton, TextBox } from '../../ui/controls.tsx'
import { useMsgBox } from '../../ui/msgBox.tsx'
import { Window } from '../../ui/Window.tsx'

/** The `.frm` text of both boxes, which "Revert to default" restores. */
export const DEFAULT_INITIAL_RANKING = '100'

export interface InitialRankingsWindowProps {
  /** Current values: the last accepted ones, else the defaults. */
  markedness: string
  faithfulness: string
  onOk: (values: { markedness: number; faithfulness: number }) => void
  onCancel: () => void
}

/** VB6 `GoodNumberPerhapsNegative`: digits with at most one point, an optional leading "-". */
export function isGoodNumberPerhapsNegative(text: string): boolean {
  return /^-?(\d+\.?\d*|\.\d+)$/.test(text) && !text.endsWith('.')
}

export function InitialRankingsWindow({
  markedness,
  faithfulness,
  onOk,
  onCancel,
}: InitialRankingsWindowProps) {
  const [mark, setMark] = useState(markedness)
  const [faith, setFaith] = useState(faithfulness)
  const msgBox = useMsgBox()

  async function ok() {
    if (!isGoodNumberPerhapsNegative(mark) || !isGoodNumberPerhapsNegative(faith)) {
      await msgBox('You must enter a number in each box.', { icon: 'exclamation' })
      return
    }
    onOk({ markedness: Number(mark), faithfulness: Number(faith) })
  }

  return (
    <Window
      title="OTSoft 2.7 - Customize Initial Rankings or Weights"
      onClose={onCancel}
      testId="initial-rankings-window"
    >
      <div className="initial-rankings-grid">
        <TextBox label="Markedness constraints" value={mark} onChange={setMark} />
        <TextBox label="Faithfulness constraints" value={faith} onChange={setFaith} />
        <CommandButton
          caption="Revert to default for &markedness"
          onClick={() => setMark(DEFAULT_INITIAL_RANKING)}
        />
        <CommandButton
          caption="Revert to default for &faithfulness"
          onClick={() => setFaith(DEFAULT_INITIAL_RANKING)}
        />
        <p className="initial-rankings-note">
          <strong>Initial constraint ranking =</strong> the ranking value that each constraint
          starts out with; the learning algorithm modifies these values to achieve a better fit to
          the data.
        </p>
        <div className="form-buttons">
          <CommandButton caption="OK" isDefault onClick={() => void ok()} />
          <CommandButton caption="Cancel" onClick={onCancel} />
        </div>
      </div>
    </Window>
  )
}
