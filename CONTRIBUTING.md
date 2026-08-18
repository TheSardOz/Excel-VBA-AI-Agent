# Contributing

Thanks for your interest. Two things to know before anything else.

## The safety architecture is non-negotiable

This tool operates on people's business-critical Excel files. Its value is
that it cannot silently damage them. Therefore, PRs that do any of the
following will be rejected regardless of the convenience gained:

- Add bypass flags (`--yes`, `--no-backup`, `--skip-verify`, or any
  equivalent)
- Weaken or skip verification, approval gates, or automatic backups
- Auto-apply any change without explicit user approval
- Dilute Rule #1 (work on copies, never originals) in docs or tooling
- Widen the macro-execution policy (named procedures, scratch copies only,
  run logging)

If a safety mechanism is genuinely wrong, open an issue and make the case —
the mechanism can evolve, but never by quiet erosion in a feature PR.

## Discovered constraints feed CLAUDE.md

CLAUDE.md's constraints section is this project's accumulated wisdom about
real Excel/VBE/COM behavior (identifier casing tables, formula evaluation
under manual calc, export artifacts, teardown pitfalls). If your work
uncovers a new behavior, documenting it there is part of the contribution.
That file is why the tool gets safer over time.

## Development setup

Mirror the README: Windows + desktop Excel + Python 3.10+ + the Trust
Center setting. `tools/check_environment.py` must pass fully.

## Testing

- Run the full suite from a **fresh venv** before submitting
  (delete `.venv`, rebuild from `requirements.txt`, run all `tests/`)
- All tests operate on scratch copies they create themselves — never on
  files in `workbooks/`, never on a user's file
- Tests must be self-sufficient: build their own fixture workbooks,
  clean up after themselves, and pass on a fresh clone with no user
  workbooks present
- Macro-running tests follow the macro policy in CLAUDE.md

## CI reality

GitHub-hosted runners have no Microsoft Office, so CI cannot exercise the
COM layer. The honest bar is local verification: the fresh-venv full-suite
run, stated in your PR. Lint and Excel-free unit tests may run in CI.

## Issues

Bug reports must include the full output of
`tools/check_environment.py` and your Windows/Excel/Python versions.
