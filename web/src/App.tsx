import '../style.css'

import { useEffect, useMemo, useRef, useState } from 'react'

import type { Tableau } from '../pkg/ot_soft.js'
import ExpandableSection from './components/ExpandableSection.tsx'
import FactorialTypologyPanel from './components/FactorialTypologyPanel.tsx'
import Footer from './components/Footer.tsx'
import type { Framework } from './components/FrameworkPanel.tsx'
import FrameworkPanel from './components/FrameworkPanel.tsx'
import GlaPanel from './components/GlaPanel.tsx'
import Header from './components/Header.tsx'
import InputPanel from './components/InputPanel.tsx'
import MaxEntPanel from './components/MaxEntPanel.tsx'
import NhgPanel from './components/NhgPanel.tsx'
import RcdPanel from './components/RcdPanel.tsx'
import TableauAnalysisPanel from './components/TableauAnalysisPanel.tsx'
import { DEFAULT_INPUT_ENCODING, InputEncodingProvider } from './contexts/inputEncodingContext.ts'
import { useLocalStorageValue } from './hooks/useLocalStorage.ts'
import type { InputEncoding } from './types.ts'
import {
  AxisMode,
  dismissInternalError,
  initWasm,
  parse_tableau,
  useInternalError,
  useWasmGeneration,
} from './wasm.ts'

const NOT_IMPLEMENTED: Record<string, string> = {}

function App() {
  const [wasmReady, setWasmReady] = useState(false)
  const [wasmError, setWasmError] = useState<string | null>(null)
  const [loadedTableau, setCurrentTableau] = useState<Tableau | null>(null)
  const [currentTableauText, setCurrentTableauText] = useState<string | null>(null)
  const [currentInputFilename, setCurrentInputFilename] = useState<string | null>(null)
  const [currentInputEncoding, setCurrentInputEncoding] =
    useState<InputEncoding>(DEFAULT_INPUT_ENCODING)
  const [parseError, setParseError] = useState<string | null>(null)
  const VALID_FRAMEWORKS = new Set<Framework>(['classical-ot', 'maxent', 'stochastic-ot', 'nhg'])
  const [framework, setFramework] = useLocalStorageValue<Framework>(
    'otsoft:framework',
    'maxent',
    (v) => VALID_FRAMEWORKS.has(v as Framework),
  )
  const VALID_AXIS_MODES = new Set([
    AxisMode.SwitchAll,
    AxisMode.SwitchWhereNeeded,
    AxisMode.NeverSwitch,
  ])
  const [axisMode, setAxisMode] = useLocalStorageValue<AxisMode>(
    'otsoft:params:tableau-axis',
    AxisMode.SwitchAll,
    (v) => VALID_AXIS_MODES.has(v as AxisMode),
  )
  const [sortByHarmony, setSortByHarmony] = useLocalStorageValue(
    'otsoft:params:sort-by-harmony',
    true, // VB6 default: checked
  )

  // loadCountRef is used as a React key on algorithm panels to force a full remount
  // (resetting their internal state) whenever a new tableau is loaded.
  const loadCountRef = useRef(0)

  // After a Rust panic the WASM module is re-created (generation bumps). Objects from the dead
  // instance are unusable, so re-parse the tableau and remount the panels.
  const generation = useWasmGeneration()
  const internalError = useInternalError()
  const currentTableau = useMemo(
    () =>
      generation > 0 && loadedTableau && currentTableauText !== null
        ? parse_tableau(currentTableauText)
        : loadedTableau,
    [generation, loadedTableau, currentTableauText],
  )

  useEffect(() => {
    async function loadWasm() {
      try {
        await initWasm()
        setWasmReady(true)
        console.log('OTSoft WebAssembly module loaded successfully')
      } catch (err) {
        console.error('Failed to load WASM module:', err)
        setWasmError('Error loading WebAssembly module. Check console for details.')
      }
    }
    loadWasm()
  }, [])

  function handleTableauLoaded(
    tableau: Tableau,
    text: string,
    filename: string,
    encoding: InputEncoding,
  ) {
    loadCountRef.current += 1
    setCurrentTableau(tableau)
    setCurrentTableauText(text)
    setCurrentInputFilename(filename)
    setCurrentInputEncoding(encoding)
    setParseError(null)
  }

  function handleParseError(error: string) {
    setParseError(error)
    setCurrentTableau(null)
    setCurrentTableauText(null)
  }

  function handleReset() {
    setCurrentTableau(null)
    setCurrentTableauText(null)
    setCurrentInputFilename(null)
    setParseError(null)
  }

  if (wasmError) {
    return (
      <>
        <div className="grain-overlay"></div>
        <div className="container">
          <Header />
          <main>
            <div
              className="status-message"
              style={{ background: '#ffe8e8', borderLeftColor: '#e74c3c' }}
            >
              <span>{wasmError}</span>
            </div>
          </main>
          <Footer />
        </div>
      </>
    )
  }

  if (!wasmReady) {
    return (
      <>
        <div className="grain-overlay"></div>
        <div className="container">
          <Header />
          <main>
            <div className="status-message">
              <div className="loading-indicator"></div>
              <span>Initializing analysis environment...</span>
            </div>
          </main>
          <Footer />
        </div>
      </>
    )
  }

  const notImplementedName = NOT_IMPLEMENTED[framework]

  return (
    <InputEncodingProvider value={currentInputEncoding}>
      <>
        <div className="grain-overlay"></div>
        <div className="container">
          <Header />
          <main>
            <div className="content">
              {internalError && (
                <div
                  className="status-message"
                  role="alert"
                  style={{ background: '#ffe8e8', borderLeftColor: '#e74c3c' }}
                >
                  <span>{internalError}</span>
                  <button type="button" onClick={dismissInternalError}>
                    Dismiss
                  </button>
                </div>
              )}

              <ExpandableSection>
                <InputPanel
                  onTableauLoaded={handleTableauLoaded}
                  onParseError={handleParseError}
                  onReset={handleReset}
                  loadedFilename={currentInputFilename}
                />
              </ExpandableSection>

              {(currentTableau || parseError) && (
                <ExpandableSection>
                  <TableauAnalysisPanel
                    tableau={currentTableau}
                    tableauText={currentTableauText}
                    parseError={parseError}
                    axisMode={axisMode}
                    onAxisModeChange={setAxisMode}
                    sortByHarmony={sortByHarmony}
                    onSortByHarmonyChange={setSortByHarmony}
                  />
                </ExpandableSection>
              )}

              {currentTableau && !parseError && (
                <ExpandableSection>
                  <FrameworkPanel framework={framework} onFrameworkChange={setFramework} />
                </ExpandableSection>
              )}

              {currentTableau && !parseError && framework === 'classical-ot' && (
                <ExpandableSection>
                  <RcdPanel
                    key={`${loadCountRef.current}-${generation}`}
                    tableau={currentTableau}
                    tableauText={currentTableauText!}
                    inputFilename={currentInputFilename}
                    axisMode={axisMode}
                    sortByHarmony={sortByHarmony}
                  />
                </ExpandableSection>
              )}

              {currentTableau && !parseError && framework === 'classical-ot' && (
                <ExpandableSection>
                  <FactorialTypologyPanel
                    key={`${loadCountRef.current}-${generation}`}
                    tableau={currentTableau}
                    tableauText={currentTableauText!}
                    inputFilename={currentInputFilename}
                    axisMode={axisMode}
                    sortByHarmony={sortByHarmony}
                  />
                </ExpandableSection>
              )}

              {currentTableau && !parseError && framework === 'maxent' && (
                <ExpandableSection>
                  <MaxEntPanel
                    key={`${loadCountRef.current}-${generation}`}
                    tableau={currentTableau}
                    tableauText={currentTableauText!}
                    inputFilename={currentInputFilename}
                  />
                </ExpandableSection>
              )}

              {currentTableau && !parseError && framework === 'nhg' && (
                <ExpandableSection>
                  <NhgPanel
                    key={`${loadCountRef.current}-${generation}`}
                    tableau={currentTableau}
                    tableauText={currentTableauText!}
                    inputFilename={currentInputFilename}
                    axisMode={axisMode}
                    sortByHarmony={sortByHarmony}
                  />
                </ExpandableSection>
              )}

              {currentTableau && !parseError && framework === 'stochastic-ot' && (
                <ExpandableSection>
                  <GlaPanel
                    key={`${loadCountRef.current}-${generation}`}
                    tableau={currentTableau}
                    tableauText={currentTableauText!}
                    inputFilename={currentInputFilename}
                    axisMode={axisMode}
                    sortByHarmony={sortByHarmony}
                  />
                </ExpandableSection>
              )}

              {currentTableau && !parseError && notImplementedName && (
                <ExpandableSection>
                  <section className="analysis-panel">
                    <div className="panel-header">
                      <h2>Analysis</h2>
                      <span className="panel-number">04</span>
                    </div>
                    <div className="rcd-status failure">
                      {notImplementedName} is not yet implemented.
                    </div>
                  </section>
                </ExpandableSection>
              )}
            </div>
          </main>
          <Footer />
        </div>
      </>
    </InputEncodingProvider>
  )
}

export default App
