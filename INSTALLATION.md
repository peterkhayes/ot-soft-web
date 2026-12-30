# Installation

## Prerequisites

- [Rust](https://rustup.rs/) (rustup installs the version pinned in `rust/rust-toolchain.toml`)
- [wasm-pack](https://github.com/wasm-bindgen/wasm-pack/releases) (CI pins its version in `.github/actions/setup-rust-wasm`)
- [Node.js](https://nodejs.org/) (for the Vite dev server)

After checkout, run `make web-install` once (installs web dependencies and the Playwright browser).

## Running the App

Build and run the development server:

```bash
make dev
```

It will serve the application from http://localhost:5173.

### Available Commands

```bash
make help     # Show all available commands
make build    # Build Rust to WebAssembly
make test     # Run Rust tests
make serve    # Start development server
make dev      # Build and serve (one command)
make web-install  # Install web deps + Playwright (once)
make web-test # Run web tests
make lint     # Clippy (warnings = errors)
make clean    # Clean build artifacts
make check    # Check Rust code without building
make fmt      # Format Rust code
```

### Project Structure

- `source/` - original VB6 source code, UI screenshots, and reference documentation
- `rust/` - rust code
- `web/` - web app code
- `examples/` - test input/output files

See `CLAUDE.md` for more information.
