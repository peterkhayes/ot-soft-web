---
status: open
type: infra
priority: medium
depends_on: []
---

# Upgrade Rust toolchain and dependencies

## Description

- Edition 2021 → 2024 (`cargo fix --edition`, via a temporary make target or by hand).
- Add `rust-toolchain.toml` pinning a stable version with the `wasm32-unknown-unknown` target, so local and CI builds match.
- `getrandom` 0.2 (`js` feature): once [seeded-rng](seeded-rng.md) lands, the VB6 `Rnd` emulation replaces it, seeded from the clock (`js_sys::Date`) like VB6's `Randomize`. Otherwise move to getrandom 0.3 (`wasm_js` feature plus the required cfg flag).
- `chrono::Local::now()` is used for output timestamps. Verify it gives local time on wasm (needs the `wasmbind` feature) rather than UTC.
- `wasm-pack`: keep it. The rustwasm GitHub org was retired in July 2025, but wasm-pack is still maintained and released (0.15). Switching to `wasm-bindgen-cli` + `wasm-opt` isn't worth it yet.
- GitHub Actions: bump `actions/*` versions in `deploy.yml`; install wasm-pack via a pinned release rather than `curl | sh` from the old rustwasm.github.io URL.

## Acceptance Criteria

- [ ] Edition 2024, pinned toolchain
- [ ] Timestamps verified on wasm
- [ ] CI uses pinned wasm-pack
