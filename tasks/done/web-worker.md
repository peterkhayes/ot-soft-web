---
status: done
type: infra
priority: low
depends_on: []
---

# Run WASM computation in a Web Worker

## Description

Follow-up to [error-handling](done/error-handling.md). Today all computation runs on the main thread: `useChunkedRunner` slices GLA/NHG/MaxEnt/FT runs into `requestAnimationFrame` chunks, and `web/src/wasm.ts` recovers from a Rust panic by loading a second WASM instance beside the dead one.

Moving the module into a Worker would:

- keep long GLA/NHG runs off the main thread (no chunking, smoother UI);
- make panic recovery simple: terminate the worker and spawn a new one, with no stale JS-side wasm objects to reconcile;
- allow real cancellation of a run.

## Notes

- Everything crossing the boundary must be structured-cloneable: results are currently wasm-bindgen objects with getters, so the Worker API should return plain data (the panels already copy results into plain state objects for GLA/MaxEnt/NHG).
- `wasm.ts` is the single gateway, so the swap should be confined to it plus `useChunkedRunner`.
- `OtError` already carries `code` and `message`; keep that shape across `postMessage`.

## Acceptance Criteria

- [x] No algorithm runs on the main thread
- [x] A forced panic (`debug_panic`) terminates and respawns the worker; the app keeps working
- [x] Web tests in `web/tests/flows` pass unchanged apart from async plumbing

## Outcome

- `web/src/engine/` (worker) owns the only WASM instance; `web/src/wasm.ts` is an async client. Plain data only crosses `postMessage`; WASM objects live only inside one worker call.
- Jobs run `run_chunk` in ~50 ms slices, yielding so cancel and other calls interleave. `useEngineJob` replaced `useChunkedRunner`.
- Panic: worker reports `last_panic_message`, main thread terminates + respawns it and rejects pending requests. The tableau is plain data, so no reparse/remount.
- Audit removed WASM exports nothing called: `run_fred`, `run_nhg`, `format_gla_multiple_runs_output`, `validate_learning_schedule`, `gla_pairwise_probabilities`, `GlaResult::format_pairwise_probabilities`, `Tableau::summary`, `NhgResult::infinity_warning`, `MaxEntResult::{iterations,use_prior,sigma_squared}` (and fields), `GlaResult::{gaussian_prior,prior_mu,prior_sigma}`; `FRedResult` is no longer exported.
