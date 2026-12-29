---
status: open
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

- [ ] No algorithm runs on the main thread
- [ ] A forced panic (`debug_panic`) terminates and respawns the worker; the app keeps working
- [ ] Web tests in `web/tests/flows` pass unchanged apart from async plumbing
