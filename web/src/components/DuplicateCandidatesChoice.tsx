interface DuplicateCandidatesChoiceProps {
  merge: boolean
  onChange: (merge: boolean) => void
}

const LABEL = 'Candidates with identical violations'

/** The answer to VB6's duplicate-violations prompt (`HuntForDuplicateViolations`). */
function DuplicateCandidatesChoice({ merge, onChange }: DuplicateCandidatesChoiceProps) {
  return (
    <div className="nhg-options">
      <div className="nhg-options-label">{LABEL}</div>
      <select
        className="algorithm-select"
        value={merge ? 'merge' : 'ignore'}
        onChange={(e) => onChange(e.target.value === 'merge')}
        aria-label={LABEL}
      >
        <option value="ignore">Proceed without merging</option>
        <option value="merge">Merge into a single virtual candidate</option>
      </select>
    </div>
  )
}

export default DuplicateCandidatesChoice
