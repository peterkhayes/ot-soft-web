---
status: done
type: infra
priority: medium
depends_on: []
---

# Upgrade web toolchain

## Description

Installed versions are a year or more behind (as of Dec 2026):

| Package | Now | Target | Notes |
|---|---|---|---|
| vite | 6.4 | 8.x | Vite 8 bundles with Rolldown |
| @vitejs/plugin-react | 4.7 | latest | |
| vitest + @vitest/browser | 3.2 | 4.x | Browser mode is stable; the Playwright provider moves to `@vitest/browser-playwright`, imported and passed as `test.browser.provider` |
| vitest-browser-react | 0.0.4 | latest | |
| typescript | 5.7 | 6.x | Try 7.x (native) only if typescript-eslint supports it |
| eslint, typescript-eslint, eslint-plugin-react-hooks | 9 / 8 / 5 | latest | react-hooks has new flat-config presets |
| vite-plugin-top-level-await | — | remove | Not needed with an ES2022+ build target |
| Node (CI) | 22 | 24 LTS | |

Also check whether `vite-plugin-wasm` is still needed with `wasm-pack --target web` (it loads the .wasm via `new URL(..., import.meta.url)`).

Local note: Homebrew `node` 25.6 on the dev Mac is broken (`libllhttp.9.3.dylib` missing). Run `brew reinstall node` before starting.

## Approach

One branch, one commit per tool: Vite, Vitest, TS, ESLint. Run `make web-test` after each.

## Acceptance Criteria

- [ ] All web checks pass on new versions
- [ ] `web/CLAUDE.md` updated for any config changes
- [ ] Upgrade Playwright, then unpin `runs-on: ubuntu-24.04` in `.github/workflows/test.yml` (Playwright 1.58 fails on ubuntu-latest = 26.04)
