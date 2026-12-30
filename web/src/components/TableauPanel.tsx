import { AxisMode, type ConstraintData, type FormData, type TableauData } from '../wasm.ts'

interface TableauPanelProps {
  tableau: TableauData
  axisMode?: AxisMode
}

/** VB6 heuristic: should this form use transposed layout in "switch where needed" mode? */
function shouldTranspose(form: FormData, totalConstraintLength: number): boolean {
  if (totalConstraintLength <= 75) return false
  const totalCandidateLength = form.candidates.reduce((sum, c) => sum + c.form.length + 2, 0)
  return totalCandidateLength < totalConstraintLength + 5
}

/**
 * Renders a tableau as per-form tables, mirroring VB6 behavior.
 *
 * VB6 always renders one table per form. The axis mode controls
 * whether each form's table is transposed (constraints as rows,
 * candidates as columns) or normal (constraints as columns,
 * candidates as rows).
 */
function TableauPanel({ tableau, axisMode = AxisMode.SwitchAll }: TableauPanelProps) {
  const { constraints, forms } = tableau

  // Precompute total constraint abbreviation length for "switch where needed" heuristic
  const totalConstraintLength = constraints.reduce((sum, c) => sum + c.abbrev.length + 1, 0)

  return (
    <div className="tableau-container">
      {forms.map((form, formIdx) => {
        const transposed =
          axisMode === AxisMode.SwitchAll ||
          (axisMode === AxisMode.SwitchWhereNeeded && shouldTranspose(form, totalConstraintLength))

        if (transposed) {
          return <TransposedFormTable key={formIdx} form={form} constraints={constraints} />
        }
        return <NormalFormTable key={formIdx} form={form} constraints={constraints} />
      })}
    </div>
  )
}

/** Format a violation value for display. */
function formatViolation(violation: number): string {
  return violation === 0 ? '' : String(violation)
}

// ── Normal (non-transposed) per-form table ───────────────────────────────

/** A single form: constraints as columns, candidates as rows. */
function NormalFormTable({ form, constraints }: { form: FormData; constraints: ConstraintData[] }) {
  const { candidates } = form
  return (
    <table className="tableau-table tableau-table--per-form">
      <thead>
        <tr className="subheader-row">
          <th>/{form.input}/</th>
          {constraints.map((c, i) => (
            <th key={i}>{c.abbrev}</th>
          ))}
        </tr>
      </thead>
      <tbody>
        {candidates.map((candidate, j) => (
          <tr className="data-row" key={j}>
            <td className="candidate-cell">
              {candidate.frequency > 0 ? '\u261E ' : '\u00A0\u00A0\u00A0'}
              {candidate.form}
            </td>
            {constraints.map((_, k) => (
              <td className="violation-cell" key={k}>
                {formatViolation(candidate.violations[k])}
              </td>
            ))}
          </tr>
        ))}
      </tbody>
    </table>
  )
}

// ── Transposed per-form table ────────────────────────────────────────────

/** A single form: candidates as columns, constraints as rows. */
function TransposedFormTable({
  form,
  constraints,
}: {
  form: FormData
  constraints: ConstraintData[]
}) {
  const { candidates } = form

  return (
    <table className="tableau-table tableau-table--transposed">
      <thead>
        <tr className="subheader-row">
          <th>/{form.input}/</th>
          {candidates.map((candidate, j) => (
            <th key={j} className="candidate-cell">
              {candidate.frequency > 0 ? '\u261E ' : ''}
              {candidate.form}
            </th>
          ))}
        </tr>
      </thead>
      <tbody>
        {constraints.map((constraint, k) => (
          <tr className="data-row" key={k}>
            <td className="constraint-label-cell">{constraint.abbrev}</td>
            {candidates.map((candidate, j) => (
              <td className="violation-cell" key={j}>
                {formatViolation(candidate.violations[k])}
              </td>
            ))}
          </tr>
        ))}
      </tbody>
    </table>
  )
}

export default TableauPanel
