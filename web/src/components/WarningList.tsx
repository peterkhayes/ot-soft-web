interface WarningListProps {
  /** Warning texts from a Rust result's `warnings()`; may contain line breaks. */
  warnings: string[]
  /** Style as a caution (VB6 MsgBox text, shown verbatim) instead of a "Note:". */
  caution?: boolean
}

/** Renders the warnings a run reported, one box each, keeping line breaks. */
function WarningList({ warnings, caution = false }: WarningListProps) {
  return warnings.map((warning) => (
    <div
      key={warning}
      className={`rcd-status warning-text${caution ? ' warning' : ''}`}
      role="note"
    >
      <span>{caution ? warning : `Note: ${warning}`}</span>
    </div>
  ))
}

export default WarningList
