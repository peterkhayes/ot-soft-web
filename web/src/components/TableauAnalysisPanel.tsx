import { useMemo } from 'react'

import type { Tableau } from '../../pkg/ot_soft.js'
import { AxisMode, format_sorted_input_file, parse_tableau } from '../../pkg/ot_soft.js'
import TableauPanel from './TableauPanel.tsx'

interface TableauAnalysisPanelProps {
  tableau: Tableau | null
  tableauText: string | null
  parseError: string | null
  axisMode: AxisMode
  onAxisModeChange: (mode: AxisMode) => void
  sortByHarmony: boolean
  onSortByHarmonyChange: (value: boolean) => void
}

/** Tableau display with its layout options (axis mode, sort by harmony), or the parse error. */
export default function TableauAnalysisPanel({
  tableau,
  tableauText,
  parseError,
  axisMode,
  onAxisModeChange,
  sortByHarmony,
  onSortByHarmonyChange,
}: TableauAnalysisPanelProps) {
  // Compute sorted tableau when sort-by-harmony is enabled.
  // Uses RCD to determine constraint ranking order, matching VB6 default behavior.
  const sortedTableau = useMemo(() => {
    if (!sortByHarmony || !tableauText) return null
    try {
      const sortedText = format_sorted_input_file(tableauText, '', 'rcd')
      return parse_tableau(sortedText)
    } catch {
      return null
    }
  }, [sortByHarmony, tableauText])

  return (
    <section className="output-panel">
      <div className="panel-header">
        <h2>Tableau Analysis</h2>
        <span className="panel-number">02</span>
      </div>
      {!parseError && (
        <div className="options-two-col">
          <div className="axis-mode-options">
            <span className="axis-mode-label">Axis layout</span>
            {(
              [
                [AxisMode.SwitchAll, 'Switch all'],
                [AxisMode.SwitchWhereNeeded, 'Switch where needed'],
                [AxisMode.NeverSwitch, 'Never switch'],
              ] as const
            ).map(([value, label]) => (
              <label key={value} className="axis-mode-option">
                <input
                  type="radio"
                  name="axis-mode"
                  value={value}
                  checked={axisMode === value}
                  onChange={() => onAxisModeChange(value)}
                />
                {label}
              </label>
            ))}
          </div>
          <div className="axis-mode-options">
            <span className="axis-mode-label">Display</span>
            <label className="axis-mode-option">
              <input
                type="checkbox"
                checked={sortByHarmony}
                onChange={(e) => onSortByHarmonyChange(e.target.checked)}
              />
              Sort candidates by harmony
            </label>
          </div>
        </div>
      )}
      {parseError ? (
        <div className="tableau-container">{'Error parsing tableau:\n\n' + parseError}</div>
      ) : (
        <TableauPanel tableau={sortedTableau ?? tableau!} axisMode={axisMode} />
      )}
    </section>
  )
}
