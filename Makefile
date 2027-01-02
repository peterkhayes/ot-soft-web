.PHONY: corpus corpus-sweep conformance-sweep build test serve dev clean help web-install web-build web-test web-tour ui-compare web-lint web-fmt web-check precommit lint fmt conformance-test watch automation-test gla-seed-recovery

# Default target
.DEFAULT_GOAL := help

# Ensure cargo and wasm-pack are in PATH
export PATH := $(HOME)/.cargo/bin:$(PATH)

help: ## Show this help message
	@echo "Available commands:"
	@echo ""
	@grep -E '^[a-zA-Z_-]+:.*?## .*$$' $(MAKEFILE_LIST) | awk 'BEGIN {FS = ":.*?## "}; {printf "  \033[36m%-15s\033[0m %s\n", $$1, $$2}'
	@echo ""
	@echo "Flags (pass as VAR=1):"
	@echo "  \033[33mVERBOSE\033[0m    Show full output (test, web-test)"
	@echo "  \033[33mFIX\033[0m        Auto-fix issues (lint, web-lint)"
	@echo "  \033[33mUPDATE\033[0m     Update snapshots (web-test)"
	@echo "  \033[33mCHECK\033[0m      Check only, no writes (web-fmt)"

build: ## Build Rust to WebAssembly
	@echo "Building Rust to WebAssembly..."
	@cd rust && wasm-pack build --target web --out-dir ../web/pkg
	@echo "✓ Build complete"

test: ## Run Rust tests
	@echo "Running Rust tests..."
ifdef VERBOSE
	@cd rust && cargo test
else
	@cd rust && cargo test --quiet
endif
	@echo "✓ Tests complete"

automation-test: ## Run unit tests for the VB6 automation scripts
	@echo "Running automation tests..."
ifdef VERBOSE
	@python3 -m unittest discover -v -s conformance/automation/tests -t conformance/automation
else
	@python3 -m unittest discover -s conformance/automation/tests -t conformance/automation
endif
	@echo "✓ Automation tests complete"

serve: ## Start Vite dev server
	@cd web && npm run dev

dev: build serve ## Build WASM and start Vite dev server

web-install: ## Install web dependencies and Playwright browser (run once after checkout)
	@cd web && npm install && npx playwright install chromium
	@echo "✓ Web install complete"

web-build: ## Build web frontend for production
	@cd web && npm run build

web-tour: ## Screenshot tour of the web UI (VB6 counterpart: vb6-ui-tour workflow)
	@rm -rf web/tests/tour/__screenshots__
	@cd web && VITE_UI_TOUR=1 npx vitest run tests/tour

UI_COMPARE_VB6 := conformance/automation/runs/vb6-ui-tour
UI_COMPARE_OUT := conformance/automation/runs/ui-compare.html

ui-compare: ## Side-by-side VB6/web UI page (VB6=<vb6-ui-tour artifact dir>; default: latest run)
ifndef VB6
	@rm -rf $(UI_COMPARE_VB6)
	@gh run download -n vb6-ui-tour -D $(UI_COMPARE_VB6) \
		$$(gh run list --workflow vb6-ui-tour.yml --status success --limit 1 --json databaseId -q '.[0].databaseId')
endif
	@$(MAKE) --no-print-directory web-tour
	@python3 conformance/automation/ui_compare.py --vb6 $(or $(VB6),$(UI_COMPARE_VB6)) \
		--web web/tests/tour/__screenshots__/web --out $(UI_COMPARE_OUT)

web-test: ## Run web frontend tests
ifdef UPDATE
	@cd web && npx vitest run $(FILTER) -u
else ifdef VERBOSE
	@cd web && VERBOSE_TESTS=1 npx vitest run $(FILTER)
else
	@cd web && npx vitest run $(FILTER)
endif

web-lint: ## Lint web frontend with ESLint
	@echo "Linting web frontend..."
ifdef FIX
	@cd web && npm run lint -- --fix
	@echo "✓ Web lint fix complete"
else
	@cd web && npm run lint
	@echo "✓ Web lint complete"
endif

web-fmt: ## Format web frontend with Prettier
ifdef CHECK
	@echo "Checking web frontend formatting..."
	@cd web && npm run fmt:check
	@echo "✓ Web format check complete"
else
	@echo "Formatting web frontend..."
	@cd web && npm run fmt
	@echo "✓ Web format complete"
endif

web-check: ## Type-check web frontend without building
	@echo "Type-checking web frontend..."
	@cd web && npx tsc -b
	@echo "✓ Web check complete"

precommit: ## Run all checks (Rust + web lint, tests, build)
	@$(MAKE) fmt CHECK=1
	@$(MAKE) lint
	@$(MAKE) test
	@$(MAKE) corpus CHECK=1
	@$(MAKE) build
	@$(MAKE) web-lint
	@$(MAKE) web-fmt CHECK=1
	@$(MAKE) web-check
	@$(MAKE) web-test

clean: ## Clean build artifacts
	@echo "Cleaning build artifacts..."
	@cd rust && cargo clean
	@rm -rf web/pkg
	@echo "✓ Clean complete"

check: ## Check Rust code without building
	@echo "Checking Rust code..."
	@cd rust && cargo check
	@echo "✓ Check complete"

lint: ## Lint Rust code with Clippy
	@echo "Linting Rust code..."
ifdef FIX
	@cd rust && cargo clippy --fix --allow-dirty -- -D warnings
	@echo "✓ Lint fix complete"
else
	@cd rust && cargo clippy -- -D warnings
	@echo "✓ Lint complete"
endif

fmt: ## Format Rust code (CHECK=1 to check only)
ifdef CHECK
	@echo "Checking Rust formatting..."
	@cd rust && cargo fmt --check
	@echo "✓ Rust format check complete"
else
	@echo "Formatting Rust code..."
	@cd rust && cargo fmt
	@echo "✓ Format complete"
endif

gla-seed-recovery: ## Recover a VB6 GLA-SOT run's Rnd seed and replay it (INPUT, HISTORY, CYCLES, PLAST_INITIAL, PLAST_FINAL)
	@cd rust && cargo run --quiet --release --example gla_seed_recovery -- \
		"$(abspath $(INPUT))" "$(abspath $(HISTORY))" $(CYCLES) $(PLAST_INITIAL) $(PLAST_FINAL) 2>/dev/null

# The library logs its progress to stderr; VERBOSE=1 shows it (and any panic message).
HIDE_LOG = $(if $(VERBOSE),,2>/dev/null)

corpus: ## Generate the synthetic conformance inputs and manifest (CHECK=1 to check only)
	@cd rust && cargo run --quiet --release --example gen_corpus -- corpus $(if $(CHECK),--check) $(HIDE_LOG)
	@echo "✓ Corpus up to date"

corpus-sweep: ## Write COUNT random tableaux from SEED to conformance/sweep (not committed)
	@cd rust && cargo run --quiet --release --example gen_corpus -- sweep $(SEED) $(COUNT) $(HIDE_LOG)

conformance-sweep: ## Compare Rust with the VB6 results in conformance/sweep
	@cd rust && CONFORMANCE_MANIFEST=conformance/sweep/manifest.json REQUIRE_GOLDEN=1 \
		cargo test --release --test conformance conformance_tests -- --nocapture \
		> ../conformance/sweep/report.txt 2>&1; status=$$?; \
		sed -n '/^error/,$$p;/^conformance: [0-9]/,$$p' ../conformance/sweep/report.txt; exit $$status

conformance-test: ## Run conformance tests against VB6 golden files
	@echo "Running conformance tests..."
	@cd rust && cargo test conformance_tests -- --nocapture
	@echo "✓ Conformance tests complete"

watch: ## Watch for changes and rebuild (requires cargo-watch)
	@echo "Watching for changes..."
	@cd rust && cargo watch -s 'wasm-pack build --target web --out-dir ../web/pkg'
