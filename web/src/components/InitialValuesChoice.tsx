import { InitialRankings } from '../wasm.ts'

interface InitialValuesChoiceProps {
  /** Radio group name (unique per panel). */
  name: string
  value: InitialRankings
  onChange: (choice: InitialRankings) => void
  /** Radio label per VB6 choice. */
  labels: Record<InitialRankings, string>
  /** Whether a previous run exists for the loaded tableau. */
  previousRunAvailable: boolean
  /** Disables every choice (e.g. when the Gaussian prior forces one). */
  disabled?: boolean
}

const CHOICE_ORDER: InitialRankings[] = [
  InitialRankings.AllSame,
  InitialRankings.MarkednessFaithfulness,
  InitialRankings.FullyCustomized,
  InitialRankings.ValuesFromPreviousRun,
]

/** The four VB6 initial-value choices, shared by GLA and NHG. */
function InitialValuesChoice({
  name,
  value,
  onChange,
  labels,
  previousRunAvailable,
  disabled = false,
}: InitialValuesChoiceProps) {
  return (
    <>
      {CHOICE_ORDER.map((choice) => {
        const noPreviousRun =
          choice === InitialRankings.ValuesFromPreviousRun && !previousRunAvailable
        return (
          <label className="nhg-checkbox" key={choice}>
            <input
              type="radio"
              name={name}
              checked={value === choice}
              disabled={disabled || noPreviousRun}
              onChange={() => onChange(choice)}
            />
            {labels[choice]}
            {noPreviousRun && ' (none yet)'}
          </label>
        )
      })}
    </>
  )
}

export default InitialValuesChoice
