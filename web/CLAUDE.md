# Web Interface

React + TypeScript + Vite presentation layer. All computational logic lives in Rust/WASM — this layer only handles display and user interaction.

## File Structure

```
web/
├── index.html
├── style.css               # All styling
├── public/favicon.svg      # "OT / SOFT" favicon (burgundy + cream from style.css)
├── vite.config.ts          # Vite 8 (base /ot-soft-web/, es2022 target; no wasm/top-level-await plugins)
├── vitest.config.ts        # Vitest 4 browser mode (provider: playwright() from @vitest/browser-playwright)
├── src/
│   ├── main.tsx            # Entry point
│   ├── App.tsx             # Page layout, WASM init, tableau state, framework routing
│   ├── constants.ts        # TINY_EXAMPLE tableau
│   ├── types.ts            # Shared types (ResultState<T> generic)
│   ├── utils.ts            # Shared helpers (makeOutputFilename, isAtDefaults)
│   ├── sound.ts            # Completion chime; `?mute` query param silences it
│   ├── wasmDefaults.ts     # Lazy-cached defaults read from Rust/WASM option constructors
│   ├── wasm.ts             # Only gateway to pkg/ot_soft.js: error mapping + panic recovery (see Key Patterns)
│   ├── contexts/
│   │   ├── downloadContext.ts     # Injectable text download (DownloadProvider, useDownload)
│   │   └── blobDownloadContext.ts # Injectable blob download (BlobDownloadProvider, useBlobDownload)
│   ├── hooks/
│   │   ├── useChunkedRunner.ts  # Chunked WASM computation with progress (chimes via sound.ts)
│   │   └── useLocalStorage.ts   # Persistent settings state
│   └── components/
│       ├── Header.tsx / Footer.tsx  # Page masthead and footer
│       ├── ExpandableSection.tsx    # Collapses tall panels behind an Expand toggle
│       ├── TableauAnalysisPanel.tsx # Tableau display + axis-mode / sort-by-harmony options
│       ├── FrameworkPanel.tsx   # Framework selector (Classical/MaxEnt/SOT/NHG)
│       ├── InputPanel.tsx       # File upload + example button
│       ├── TableauPanel.tsx     # Tableau table display
│       ├── GlaPanel.tsx         # Stochastic OT / GLA (orchestrator)
│       ├── gla/                 # GLA sub-components
│       │   ├── types.ts         # Shared types (GlaResultState, GlaParams, SetGlaParams)
│       │   ├── GlaFrameworkOptions.tsx   # Framework radio (Stochastic OT / MaxEnt)
│       │   ├── GlaParameterInputs.tsx    # Cycles, plasticity, test trials
│       │   ├── GlaOptionsGrid.tsx        # Learning schedule, multiple runs, output options
│       │   ├── GlaInitialRankingsOptions.tsx  # Initial values choice + ModelParameters.txt editor
│       │   └── GlaResults.tsx            # Result display (values, forms, Hasse, pairwise, active)
│       ├── NhgPanel.tsx         # Noisy Harmonic Grammar
│       ├── nhg/                 # NHG sub-components
│       │   ├── types.ts         # Shared types (NhgResultState, NhgParams, SetNhgParams)
│       │   ├── NhgParameterInputs.tsx   # Cycles, plasticity, test trials
│       │   ├── NhgNoiseOptions.tsx      # Noise variant checkboxes
│       │   ├── NhgScheduleOptions.tsx   # Learning schedule + output options
│       │   └── NhgResults.tsx           # Weights, forms matchup
│       ├── RcdPanel.tsx         # Classical OT — RCD / BCD / LFCD (includes FRed Hasse diagram)
│       ├── rcd/                 # RCD sub-components
│       │   ├── types.ts         # Shared types, algorithm labels/descriptions
│       │   ├── RcdOptions.tsx   # Algorithm selector, ranking argumentation, a priori
│       │   └── RcdResults.tsx   # Strata display, Hasse diagram
│       ├── MaxEntPanel.tsx      # Maximum Entropy
│       ├── maxent/              # MaxEnt sub-components
│       │   ├── types.ts         # Shared types (MaxEntResultState, MaxEntParams)
│       │   ├── MaxEntParameterInputs.tsx  # Iterations, weight bounds
│       │   ├── MaxEntOptions.tsx          # Prior, output options
│       │   └── MaxEntResults.tsx          # Weights, predicted probabilities
│       ├── FactorialTypologyPanel.tsx  # Factorial Typology (orchestrator)
│       ├── ft/                  # Factorial Typology sub-components
│       │   ├── types.ts         # Shared types (FtResultData, FtParams)
│       │   ├── FtOptions.tsx    # Output options, a priori rankings
│       │   └── FtResults.tsx    # Patterns table, winners, t-order
│       ├── RunButton.tsx        # Primary run button (play icon / hourglass while loading)
│       ├── RunnerProgressBar.tsx # Progress bar for chunked runners
│       ├── WarningList.tsx      # Renders a result's warnings() (VB6 MsgBox texts), keeping line breaks
│       ├── AprioriOptions.tsx   # A priori rankings section (GLA, NHG)
│       ├── TextFileEditor.tsx   # Textarea with file load/save, used for a priori rankings and schedules
│       ├── DownloadMenu.tsx     # WAI-ARIA menu button for download actions (used by all panels + Hasse)
│       └── HasseDiagram.tsx     # Hasse diagram viewer (lazy-loads @viz-js/viz, SVG + PNG export)
├── tests/
│   ├── setup.ts            # Suite-wide beforeEach (localStorage.clear, AudioContext stub)
│   ├── helpers.tsx         # Shared renderApp / loadExample / loadFile utilities
│   ├── utils.test.ts       # Pure unit tests for makeOutputFilename
│   └── flows/
│       ├── internal-error.test.tsx  # OtError passthrough + panic recovery
│       ├── axis-mode.test.tsx  # Tableau axis toggle (switch all / transposed)
│       ├── rcd.test.tsx    # Classical OT full flow + file upload
│       ├── maxent.test.tsx
│       ├── factorial-typology.test.tsx
│       ├── gla.test.tsx    # Structural assertions only (stochastic)
│       ├── nhg.test.tsx    # Structural assertions only (stochastic)
│       └── hasse.test.tsx  # Hasse diagram: SVG render + export buttons + hidden-when-disabled
└── pkg/                    # WASM output (generated by wasm-pack)
```

## Panel UI Ordering Conventions

Within each algorithm panel, UI elements must appear in this order:

1. **Prerequisite selectors** (e.g. algorithm dropdown) — controls that determine which other options are shown, placed first
2. **Configuration options** (checkboxes, numeric inputs) — general settings grouped in `nhg-options` or `maxent-params` sections
3. **Text/file inputs** (e.g. "A priori rankings") — near the bottom, above action buttons
4. **Action buttons** (Run, Download, Reset) — always last, in the `action-bar` div

Section sub-headers (`.nhg-options-label`) must:
- Use sentence case (only initial capitalization): e.g. "Ranking argumentation", not "Ranking Argumentation"
- Omit trailing colons: e.g. "Prior", not "Prior:"

## Key Patterns

- Import WASM functions and classes from `src/wasm.ts`, never from `pkg/ot_soft.js` (type-only imports are fine). Wrapped calls throw `WasmError` (`kind` `'ot'` with the Rust `OtError` `code`, or `'internal'`); `String(err)` is the user-facing message, so panels' existing error displays work unchanged. Code calling runner methods directly (`useChunkedRunner`) must pass caught errors through `handleWasmError`. A Rust panic (`WebAssembly.RuntimeError`) is shown as "Internal error — please report: <panic message>", the module is re-created, and `App` re-parses the tableau and remounts panels (`useWasmGeneration`, `useInternalError`). WASM objects held across a re-creation are dead, so keep long-lived state as plain data. Test recovery with `debug_panic()` (`tests/flows/internal-error.test.tsx`).
- WASM is initialized in `App.tsx` via `initWasm()` (from `wasm.ts`) in a `useEffect`
- WASM types from `pkg/ot_soft.d.ts` are used directly (fully type-safe)
- Each algorithm panel manages its own result state and is self-contained
- Algorithm params are persisted to localStorage via the `useLocalStorage` hook
- Downloads: panels call `useDownload()` with text; it encodes in Rust (`encode_output`) using the loaded file's encoding (`InputEncodingContext`, set by `App` from `decodeInputFile` in `inputFile.ts`; UTF-8 for the example) and hands bytes to the injectable `DownloadContext` (tests capture `bytes` and decoded `content`). Pass `{ html: true }` for HTML

## Testing

Tests use **Vitest browser mode** (Playwright/Chromium provider). WASM runs in a real browser so no mocking of `fetch` or `WebAssembly` is needed.

Import `page` from `vitest/browser` (not `@vitest/browser/context`). Run with `make web-test`.

ESLint uses only the classic react-hooks rules (`rules-of-hooks`, `exhaustive-deps`), not the React Compiler rules in the plugin's `recommended` preset.

### Adding tests for a new feature

Every new algorithm panel must have a corresponding `web/tests/flows/<name>.test.tsx`. Use the existing flow tests as a template: load the example file, run the algorithm, and assert on the result.

### Snapshot strategy

- **Deterministic algorithms** (RCD, MaxEnt, FT): inline text snapshots on download content — captured on first run, compared on future runs
- **Stochastic algorithms** (GLA, NHG): structural assertions only (check headings, log-likelihood label, download filename); no content snapshots

### Download testing

`renderApp()` in `helpers.tsx` wraps `<App>` with a `<DownloadProvider>` spy. It returns a `CapturedDownload[]` array that accumulates `{ content, filename }` for every download triggered during the test.

### Updating snapshots

After an intentional formatter change, run `make web-test UPDATE=1` to regenerate inline snapshots.
