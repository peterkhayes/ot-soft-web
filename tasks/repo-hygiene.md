---
status: open
type: infra
priority: medium
depends_on: []
---

# Repository hygiene

## Description

Small cleanups found during the Dec 2026 review.

- `rust/Cargo.lock` is gitignored. This crate builds a deployed application, so the lockfile should be committed for reproducible builds and CI caching.
- `.gitignore` lists `conformance/manifest.json` and `conformance/CLAUDE.md`, but both are tracked. Remove the stale entries.
- `tasks/` holds ~40 finished task files (`status: done`, plus some `cq-*` files with no frontmatter). Move finished ones to `tasks/done/` so `tasks/` reflects open work. Update `.claude/commands/do-task.md` to move files there on completion.
- `.tmp/` at the repo root is empty and ignored; delete it.

## Acceptance Criteria

- [ ] `Cargo.lock` committed, ignore entry removed
- [ ] Stale `.gitignore` entries removed
- [ ] Done tasks archived to `tasks/done/`; `do-task` workflow updated
