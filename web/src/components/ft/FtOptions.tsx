import TextFileEditor from '../TextFileEditor.tsx'
import type { FtParams, SetFtParams } from './types.ts'

interface FtOptionsProps {
  params: FtParams
  setParams: SetFtParams
  aprioriText: string
  setAprioriText: (text: string) => void
  showApriori: boolean
  setShowApriori: (show: boolean) => void
}

function FtOptions({
  params,
  setParams,
  aprioriText,
  setAprioriText,
  showApriori,
  setShowApriori,
}: FtOptionsProps) {
  const {
    includeFullListing,
    includeTableaux,
    mergeDuplicates,
    includeFred,
    useMib,
    showDetails,
    includeMiniTableaux,
    includeFtsum,
    includeCompactSum,
  } = params

  return (
    <>
      <div className="nhg-options">
        <div className="nhg-options-label">Output options</div>
        <label className="nhg-checkbox">
          <input
            type="checkbox"
            checked={includeFullListing}
            onChange={(e) =>
              // As in VB6, tableaux make no sense without the rankings they accompany.
              setParams(
                e.target.checked
                  ? { includeFullListing: true }
                  : { includeFullListing: false, includeTableaux: false },
              )
            }
          />
          Include rankings in results
        </label>

        <label className="nhg-checkbox">
          <input
            type="checkbox"
            checked={includeTableaux}
            onChange={(e) =>
              setParams(
                e.target.checked
                  ? { includeTableaux: true, includeFullListing: true }
                  : { includeTableaux: false },
              )
            }
          />
          Include tableaux in results
        </label>

        <label className="nhg-checkbox">
          <input
            type="checkbox"
            checked={includeFtsum}
            onChange={(e) => setParams({ includeFtsum: e.target.checked })}
          />
          Generate FTSum file
        </label>

        <label className="nhg-checkbox">
          <input
            type="checkbox"
            checked={includeCompactSum}
            onChange={(e) => setParams({ includeCompactSum: e.target.checked })}
          />
          Generate CompactSum file
        </label>
      </div>

      {includeTableaux && (
        <div className="nhg-options">
          <div className="nhg-options-label">Ranking argumentation</div>
          <label className="nhg-checkbox">
            <input
              type="checkbox"
              checked={includeFred}
              onChange={(e) => setParams({ includeFred: e.target.checked })}
            />
            Include ranking arguments
          </label>
          {includeFred && (
            <>
              <label className="nhg-checkbox nhg-checkbox-indent">
                <input
                  type="checkbox"
                  checked={useMib}
                  onChange={(e) => setParams({ useMib: e.target.checked })}
                />
                Use Most Informative Basis
              </label>
              <label className="nhg-checkbox nhg-checkbox-indent">
                <input
                  type="checkbox"
                  checked={showDetails}
                  onChange={(e) => setParams({ showDetails: e.target.checked })}
                />
                Show details of argumentation
              </label>
              <label className="nhg-checkbox nhg-checkbox-indent">
                <input
                  type="checkbox"
                  checked={includeMiniTableaux}
                  onChange={(e) => setParams({ includeMiniTableaux: e.target.checked })}
                />
                Include illustrative minitableaux
              </label>
            </>
          )}
        </div>
      )}

      <div className="nhg-options">
        <div className="nhg-options-label">Candidates with identical violations</div>
        <select
          className="algorithm-select"
          value={mergeDuplicates ? 'merge' : 'ignore'}
          onChange={(e) => setParams({ mergeDuplicates: e.target.value === 'merge' })}
          aria-label="Candidates with identical violations"
        >
          <option value="ignore">Proceed without merging</option>
          <option value="merge">Merge into a single virtual candidate</option>
        </select>
      </div>

      <div className="nhg-options">
        <div className="nhg-options-label">A priori rankings</div>
        <label className="nhg-checkbox">
          <input
            type="checkbox"
            checked={showApriori}
            onChange={(e) => {
              setShowApriori(e.target.checked)
              if (!e.target.checked) setAprioriText('')
            }}
          />
          Use a priori rankings
        </label>
        {showApriori && (
          <TextFileEditor
            value={aprioriText}
            onChange={setAprioriText}
            hint="Tab-delimited constraint x constraint matrix (abbreviations must match current tableau)."
            placeholder="Load from file or paste content here..."
            testId="ft-apriori-file-input"
          />
        )}
      </div>
    </>
  )
}

export default FtOptions
