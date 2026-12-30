---
status: done
type: infra
priority: medium
depends_on: []
---

# Upgrade Rust toolchain and dependencies

## Description

- Edition 2021 → 2024 (`cargo fix --edition`, via a temporary make target or by hand).
- `rust/rust-toolchain.toml` pins 1.93.1 (added so CI matches local). Bump to current stable and fix the new clippy lints CI hit (manual_range_contains-style `if` guard, needless_range_loop in apriori/FT/etc.).
- `getrandom` 0.2 (`js` feature): once [seeded-rng](../seeded-rng.md) lands, the VB6 `Rnd` emulation replaces it, seeded from the clock (`js_sys::Date`) like VB6's `Randomize`. Otherwise move to getrandom 0.3 (`wasm_js` feature plus the required cfg flag).
- `chrono::Local::now()` is used for output timestamps. Verify it gives local time on wasm (needs the `wasmbind` feature) rather than UTC.
- `wasm-pack`: keep it. The rustwasm GitHub org was retired in July 2025, but wasm-pack is still maintained and released (0.15). Switching to `wasm-bindgen-cli` + `wasm-opt` isn't worth it yet.
- GitHub Actions: bump `actions/*` versions in `deploy.yml`; install wasm-pack via a pinned release rather than `curl | sh` from the old rustwasm.github.io URL.

## Acceptance Criteria

- [x] Edition 2024, pinned toolchain
- [x] Timestamps verified on wasm
- [x] CI uses pinned wasm-pack
