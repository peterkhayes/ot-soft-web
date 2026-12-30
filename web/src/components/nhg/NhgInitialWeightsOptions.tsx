import { InitialRankings } from '../../wasm.ts'
import InitialValuesChoice from '../InitialValuesChoice.tsx'
import TextFileEditor from '../TextFileEditor.tsx'
import type { NhgParams, SetNhgParams } from './types.ts'

interface NhgInitialWeightsOptionsProps {
  params: NhgParams
  setParams: SetNhgParams
  /** Starting text for a customized file: one `abbreviation<TAB>100` line per constraint. */
  template: string
  /** Weights saved from an earlier run of this tableau, if any. */
  previousWeightsAvailable: boolean
}

const LABELS: Record<InitialRankings, string> = {
  [InitialRankings.AllSame]: 'All constraints start at 0',
  [InitialRankings.MarkednessFaithfulness]:
    'Separate initial weights for markedness and faithfulness',
  [InitialRankings.FullyCustomized]: 'Customized initial weights',
  [InitialRankings.ValuesFromPreviousRun]: 'Weights from the previous run',
}

function NhgInitialWeightsOptions({
  params,
  setParams,
  template,
  previousWeightsAvailable,
}: NhgInitialWeightsOptionsProps) {
  const { initialWeightsMode, initialWeightMark, initialWeightFaith, initialWeightsText } = params

  function chooseMode(mode: InitialRankings) {
    // A customized file starts from the template the first time it is chosen.
    const needsTemplate =
      mode === InitialRankings.FullyCustomized && initialWeightsText.trim() === ''
    setParams(
      needsTemplate
        ? { initialWeightsMode: mode, initialWeightsText: template }
        : { initialWeightsMode: mode },
    )
  }

  return (
    <div className="nhg-options" data-testid="nhg-initial-weights">
      <div className="nhg-options-label">Initial weights</div>
      <InitialValuesChoice
        name="nhg-initial-weights"
        value={initialWeightsMode}
        onChange={chooseMode}
        labels={LABELS}
        previousRunAvailable={previousWeightsAvailable}
      />
      {initialWeightsMode === InitialRankings.MarkednessFaithfulness && (
        <div className="maxent-params">
          <label className="param-label">
            Markedness
            <input
              type="number"
              className="param-input"
              value={initialWeightMark}
              onChange={(e) => setParams({ initialWeightMark: parseFloat(e.target.value) || 0 })}
            />
          </label>
          <label className="param-label">
            Faithfulness
            <input
              type="number"
              className="param-input"
              value={initialWeightFaith}
              onChange={(e) => setParams({ initialWeightFaith: parseFloat(e.target.value) || 0 })}
            />
          </label>
        </div>
      )}
      {initialWeightsMode === InitialRankings.FullyCustomized && (
        <TextFileEditor
          value={initialWeightsText}
          onChange={(text) => setParams({ initialWeightsText: text })}
          defaultValue={template}
          hint="One line per constraint, in the order of the tableau: abbreviation, tab, weight"
          testId="nhg-initial-weights-file-input"
        />
      )}
    </div>
  )
}

export default NhgInitialWeightsOptions
