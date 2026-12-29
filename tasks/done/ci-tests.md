---
status: done
type: infra
priority: high
depends_on: []
---

# Run tests in CI

## Description

`.github/workflows/deploy.yml` only builds and deploys to GitHub Pages. No workflow runs lint, unit tests, conformance tests or web tests, so regressions can ship straight to the live site.

## Approach

- Add a `test.yml` workflow on `pull_request` and `push` to `main` that runs `make lint`, `make test`, `make conformance-test`, `make web-lint`, `make web-fmt CHECK=1`, `make web-check`, `make web-test` (install Playwright Chromium via `make web-install`).
- Make the deploy job depend on tests passing (or `needs:` the test workflow).
- Cache `~/.cargo` and `rust/target` keyed on `Cargo.lock` (see [repo-hygiene](repo-hygiene.md)).

## Acceptance Criteria

- [x] PRs show a green/red test check
- [x] Deploy does not run if tests fail (implemented via `needs: test` calling `test.yml`; verified only once it runs on GitHub)
