# Web Interface

React + TypeScript + Vite presentation layer. All computational logic lives in Rust/WASM — this layer only handles display and user interaction.

## The VB6 UI model

The UI mirrors VB6 OTSoft form by form, so a VB6 user knows where to click: same windows, menus, menu items, captions (with `&` access keys), control types, initial states (checked / hidden / disabled), show-hide rules and MsgBox texts (verbatim). Styling is loose. Forms live in `src/forms/<form>/`, each header naming its VB6 form.

- Hidden in VB6 → hidden (`visible: false`); disabled → disabled.
- VB6 items the web lacks: no meaning in a browser (Exit, MS Word/Paint, auxiliary-software settings, temp/debug files) → dropped, unless a natural replacement exists (manual → website; print → browser print); meaningful but not ported yet → `notYetAvailable(caption)` (greyed out, with a hover note). `tests/flows/menus.test.tsx` checks every window's menus against VB6's; its `DROPPED_*` lists give the reasons.
- Files VB6 writes go into the in-memory `FilesFor<name>` folder (`useOutputFiles`), under VB6 names (`outputFileNames`). The internal viewer (`ResultsViewer`) downloads one file or the folder (zip). Files the user makes or edits (a priori, ModelParameters, schedules, MostRecent*) are written with `persist: true` and survive reloads; their existence is VB6 state.
- Files VB6 opens in Notepad/Excel open in `FileEditorWindow`. VB6's settings file → `useLocalStorage`.
- MsgBoxes: `useMsgBox()` (in-page modal). Secondary forms: `Window` (modal `<dialog>`).
- VB6 logic bugs are reproduced; a form's header or the code notes where the port differs.

## File Structure

```
web/
├── style.css               # All shared styling (Windows-like chrome); forms may add their own .css
├── vitest.config.ts        # Vitest 4 browser mode (Playwright)
├── src/
│   ├── App.tsx             # WASM init, current input file + recent files, providers, MainWindow
│   ├── wasm.ts             # Main-thread client of the engine worker (async calls/jobs, errors, panic recovery)
│   ├── wasmDefaults.ts     # Option defaults from Rust (loaded by initWasm)
│   ├── constants.ts        # TINY_EXAMPLE (TinyIllustrativeFile.txt)
│   ├── sound.ts            # Completion chime; `?mute` silences it
│   ├── engine/             # Runs in the Web Worker; the only code that loads pkg/ot_soft.js
│   │   ├── calls.ts / jobs.ts   # One-shot calls / time-sliced ChunkedRunner jobs
│   │   ├── results.ts      # Plain-data job results
│   │   └── worker.ts, wasmData.ts, types.ts
│   ├── ui/                 # VB6 control primitives
│   │   ├── Window.tsx      # WindowFrame (title bar + menus + body), Window (modal dialog)
│   │   ├── MenuBar.tsx     # Menu bar: Alt+letter, arrows, checks, submenus, hidden/disabled items
│   │   ├── controls.tsx    # Frame, CommandButton, CheckBox, OptionButton, TextBox
│   │   ├── msgBox.tsx      # MsgBoxProvider / useMsgBox (VB6 MsgBox buttons and icons)
│   │   └── caption.tsx     # `&` access-key captions
│   ├── session/
│   │   ├── inputFile.ts    # InputFile, VB6 output file names, FilesFor<name> paths
│   │   ├── outputFiles.tsx # The FilesFor<name> folder: write/get/remove/download/zip, persisted files
│   │   └── recentFiles.ts  # File ▸ Open recent
│   ├── forms/
│   │   ├── main/           # Form1 (Main.frm): MainWindow, settings, runs (classical, FT), messages
│   │   ├── gla/            # GLA window (boersma.frm): Stochastic OT + online MaxEnt
│   │   ├── nhg/            # NoisyHarmonicGrammar.frm
│   │   ├── maxent/         # MyMaxEnt.frm (batch MaxEnt)
│   │   ├── dialogs/        # About, Draft print, Hasse, Initial rankings
│   │   ├── learnerWindows.ts  # Props the main window gives learner windows
│   │   ├── learnerJob.ts   # Run/Cancel of a learner's engine job
│   │   ├── aprioriFile.ts  # "Make or edit a file containing a priori rankings"
│   │   ├── vbNumbers.ts    # VB6 Val / number formatting for text boxes
│   │   ├── FileEditorWindow.tsx, ResultsViewer.tsx, HasseImage.tsx
│   ├── contexts/           # Injectable downloads (text → bytes via Rust, blobs); input encoding
│   └── hooks/              # useLocalStorage
└── tests/
    ├── setup.ts, helpers.tsx   # renderApp, chooseMenu, answerMsgBox, rankClassical, viewResults, downloadFolder…
    ├── menus.ts            # readMenus: a window's menu tree as text (VB6 tour format)
    ├── engine.test.ts
    ├── flows/              # One file per window/feature (rcd, factorial-typology, gla, nhg, maxent, hasse, dialogs, axis-mode, internal-error, menus; vb6-menus/: VB6 menu dumps)
    └── tour/               # `make web-tour`: screenshots for `make ui-compare` (not a test)
```

## Key Patterns

- All WASM runs in a Web Worker (`src/engine/`). Components import engine functions from `src/wasm.ts` only; they are async and exchange **plain data only** (no WASM objects on the main thread). New engine functionality: add a call to `engine/calls.ts` or a job to `engine/jobs.ts`, then export it from `wasm.ts`; WASM objects created in the worker are freed before the call returns.
- Errors: engine calls reject with `WasmError` (`kind` `'ot'` with the Rust `OtError` `code`, or `'internal'`); `String(err)` is the user-facing message. A Rust panic is shown as "Internal error — please report: <panic message>" (`useInternalError`); the worker is respawned. Test recovery with `debug_panic()`.
- Downloads go through `DownloadContext` (bytes, encoded in Rust with the input's encoding) and `BlobDownloadContext`; tests inject spies.

## Testing

Vitest browser mode (Playwright/Chromium); WASM runs for real. Import `page` from `vitest/browser`. Run with `make web-test` (`FILTER=rcd` for one file).

ESLint uses only the classic react-hooks rules (`rules-of-hooks`, `exhaustive-deps`).

- Drive the UI as a user would: menus (`chooseMenu('View', 'Show how ranking was done')`), option buttons, MsgBoxes (`answerMsgBox`). Check output files through the viewer's download buttons or `downloadFolder`.
- **Deterministic outputs** (classical, FT, batch MaxEnt): inline snapshots of file contents. **Stochastic** (GLA, NHG): structural assertions only.
- After an intentional formatter change: `make web-test UPDATE=1`.
