import type { GlaParams, SetGlaParams } from './types.ts'

interface GlaFrameworkOptionsProps {
  params: GlaParams
  setParams: SetGlaParams
}

function GlaFrameworkOptions({ params, setParams }: GlaFrameworkOptionsProps) {
  const { maxentMode, magriUpdateRule, negativeWeightsOk, gaussianPrior } = params

  return (
    <div className="nhg-options">
      <div className="nhg-options-label">Framework</div>
      <label className="nhg-checkbox">
        <input
          type="radio"
          name="gla-mode"
          checked={!maxentMode}
          onChange={() => setParams({ maxentMode: false })}
        />
        Stochastic OT (ranking values)
      </label>
      {!maxentMode && (
        <label className="nhg-checkbox nhg-checkbox-indent">
          <input
            type="checkbox"
            checked={magriUpdateRule}
            onChange={(e) => setParams({ magriUpdateRule: e.target.checked })}
          />
          Use the Magri update rule
        </label>
      )}
      <label className="nhg-checkbox">
        <input
          type="radio"
          name="gla-mode"
          checked={maxentMode}
          onChange={() => setParams({ maxentMode: true })}
        />
        Online MaxEnt (weights)
      </label>
      {maxentMode && (
        <>
          <label className="nhg-checkbox nhg-checkbox-indent">
            <input
              type="checkbox"
              checked={negativeWeightsOk}
              onChange={(e) => setParams({ negativeWeightsOk: e.target.checked })}
            />
            Allow constraint weights to go negative
          </label>
          <label className="nhg-checkbox nhg-checkbox-indent">
            <input
              type="checkbox"
              checked={gaussianPrior}
              onChange={(e) => setParams({ gaussianPrior: e.target.checked })}
            />
            Gaussian prior (Mu and Sigma per constraint, from the initial values below)
          </label>
        </>
      )}
    </div>
  )
}

export default GlaFrameworkOptions
