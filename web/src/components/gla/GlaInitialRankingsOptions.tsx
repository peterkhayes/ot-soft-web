import { gla_model_parameters_template, InitialRankings } from '../../wasm.ts'
import TextFileEditor from '../TextFileEditor.tsx'
import type { GlaParams, SetGlaParams } from './types.ts'

interface GlaInitialRankingsOptionsProps {
  params: GlaParams
  setParams: SetGlaParams
  tableauText: string
  /** The previous run's final values, as VB6's MostRecentRankingValues.txt; empty if none yet. */
  previousRunValuesText: string
}

const CHOICES: { value: InitialRankings; label: string }[] = [
  { value: InitialRankings.AllSame, label: 'Use default initial values (all same)' },
  {
    value: InitialRankings.MarkednessFaithfulness,
    label: 'Use separate initial values for Markedness and Faithfulness',
  },
  { value: InitialRankings.FullyCustomized, label: 'Use fully customized initial values' },
  {
    value: InitialRankings.ValuesFromPreviousRun,
    label: 'Use results of previous run as initial values',
  },
]

/** VB6 "Initial ranking values/weights" menu, plus the file behind the fully customized choice. */
function GlaInitialRankingsOptions({
  params,
  setParams,
  tableauText,
  previousRunValuesText,
}: GlaInitialRankingsOptionsProps) {
  const { initialRankings, customRankMark, customRankFaith, initialRankingsText, maxentMode } =
    params
  const gaussianPrior = maxentMode && params.gaussianPrior
  // The Gaussian prior forces the customized file (VB6 RunGLA).
  const choice = gaussianPrior ? InitialRankings.FullyCustomized : initialRankings
  const noPreviousRun = previousRunValuesText === ''

  return (
    <div className="nhg-options" data-testid="gla-initial-rankings">
      <div className="nhg-options-label">Initial ranking values/weights</div>
      {CHOICES.map(({ value, label }) => (
        <label className="nhg-checkbox" key={value}>
          <input
            type="radio"
            name="gla-initial-rankings"
            checked={choice === value}
            disabled={
              gaussianPrior || (value === InitialRankings.ValuesFromPreviousRun && noPreviousRun)
            }
            onChange={() => setParams({ initialRankings: value })}
          />
          {label}
          {value === InitialRankings.ValuesFromPreviousRun && noPreviousRun && ' (none yet)'}
        </label>
      ))}
      {gaussianPrior && (
        <div className="text-file-editor-hint">
          The Gaussian prior reads Mu and Sigma for each constraint from the customized initial
          values.
        </div>
      )}
      {choice === InitialRankings.MarkednessFaithfulness && (
        <>
          <label className="param-label">
            Markedness constraints
            <input
              type="number"
              className="param-input"
              value={customRankMark}
              onChange={(e) => setParams({ customRankMark: parseFloat(e.target.value) || 0 })}
            />
          </label>
          <label className="param-label">
            Faithfulness constraints
            <input
              type="number"
              className="param-input"
              value={customRankFaith}
              onChange={(e) => setParams({ customRankFaith: parseFloat(e.target.value) || 0 })}
            />
          </label>
        </>
      )}
      {choice === InitialRankings.FullyCustomized && (
        <TextFileEditor
          value={initialRankingsText}
          onChange={(text) => setParams({ initialRankingsText: text })}
          defaultValue={gla_model_parameters_template(tableauText, maxentMode)}
          hint="Tab-delimited: Constraint, Initial value, and (for the Gaussian prior) Mu and Sigma. Use “Reset to default” to start from a template."
          placeholder="Load from file or paste content here…"
          testId="gla-initial-rankings-file-input"
        />
      )}
    </div>
  )
}

export default GlaInitialRankingsOptions
