import { InitialWeightsMode } from '../../wasm.ts'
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

const MODE_LABELS: { mode: InitialWeightsMode; label: string }[] = [
  { mode: InitialWeightsMode.Default, label: 'All constraints start at 0' },
  {
    mode: InitialWeightsMode.SeparateMarkFaith,
    label: 'Separate initial weights for markedness and faithfulness',
  },
  { mode: InitialWeightsMode.Customized, label: 'Customized initial weights' },
  { mode: InitialWeightsMode.PreviousRun, label: 'Weights from the previous run' },
]

function NhgInitialWeightsOptions({
  params,
  setParams,
  template,
  previousWeightsAvailable,
}: NhgInitialWeightsOptionsProps) {
  const { initialWeightsMode, initialWeightMark, initialWeightFaith, initialWeightsText } = params

  function chooseMode(mode: InitialWeightsMode) {
    // A customized file starts from the template the first time it is chosen.
    const needsTemplate = mode === InitialWeightsMode.Customized && initialWeightsText.trim() === ''
    setParams(
      needsTemplate
        ? { initialWeightsMode: mode, initialWeightsText: template }
        : { initialWeightsMode: mode },
    )
  }

  return (
    <div className="nhg-options" data-testid="nhg-initial-weights">
      <div className="nhg-options-label">Initial weights</div>
      {MODE_LABELS.map(({ mode, label }) => (
        <label className="nhg-checkbox" key={mode}>
          <input
            type="radio"
            name="nhg-initial-weights"
            checked={initialWeightsMode === mode}
            disabled={mode === InitialWeightsMode.PreviousRun && !previousWeightsAvailable}
            onChange={() => chooseMode(mode)}
          />
          {label}
        </label>
      ))}
      {initialWeightsMode === InitialWeightsMode.SeparateMarkFaith && (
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
      {initialWeightsMode === InitialWeightsMode.Customized && (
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
