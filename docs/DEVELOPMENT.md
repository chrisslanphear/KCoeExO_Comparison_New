Development Workflow

Source of truth
- `src/vba/**` exported modules/classes
- `config/**` JSON configs

Export / import VBA
- Use `scripts/export_vba.ps1` and `scripts/import_vba.ps1` as stubs.
- In practice, many teams use Rubberduck or similar tooling to export/import modules.
- Keep the workbook binary out of git; commit only text modules/configs/docs.

Build artifacts
- Build output (e.g., `.xlam`) should live in `/dist` and is not committed.

Version bump
- Update `src/vba/modules/modVersion.bas` before packaging a new add-in.
- Record notable changes in `docs/CHANGELOG.md`.

Regression harness (outside Excel modules)
- Use `scripts/run_regression.ps1` to run a repeatable smoke suite through Excel COM against `templates\\matcher_Dev.xlsm`.
- Default fixtures are expected under `tests\\fixtures\\synthetic`.
- Regenerate deterministic synthetic fixtures and parity baseline with:
  `powershell -ExecutionPolicy Bypass -File .\\scripts\\generate_synthetic_fixtures.ps1`
- Script runs `InitializeWorkbook`, launches ClientMatcher, loads internal data, and executes `PTC`, `PWM`, and `PRM` external runs.
- Live smoke tests can pass real file names directly:
  `powershell -ExecutionPolicy Bypass -File .\\scripts\\run_regression.ps1 -FixtureRoot "<folder>" -InternalFileName "<internal.csv>" -PtcFileName "<ptc.csv>" -PwmFileName "<pwm.csv>" -PrmFileName "<prm.csv>"`
- Use this before packaging to catch regressions without manual UI-only testing.
- Example:
  `powershell -ExecutionPolicy Bypass -File .\\scripts\\run_regression.ps1`

## Release Hardening Status

Completed

1. Parity checks now use `MatchedCount` and reason-distribution drift, not row-count proxy.
2. Parity remains warn-only; harness hard-fails only operational defects/errors.
3. Deterministic synthetic baseline is tracked in `tests/fixtures/synthetic/parity-baseline.json`.
4. Stable row keys are implemented and used in match-output linkage.
5. Config resolution is add-in-centric with workbook fallback only when add-in config is missing.
6. Run-scoped warnings/errors are logged with `RunId` where context exists.
7. Regression summary includes warning observability fields:
8. `WarnCountByComponent`
9. `TopWarnings`
10. Live smoke tests support direct file-name parameters (no temp rename mapping needed).
11. Config resolution behavior is script-verified:
12. `powershell -ExecutionPolicy Bypass -File .\\scripts\\verify_config_resolution.ps1`
13. Troubleshooting guide added:
14. `docs/TROUBLESHOOTING.md`

## Next Backlog

1. Automate VBA export/import/build/sign scripts (replace placeholders in `scripts/export_vba.ps1`, `scripts/import_vba.ps1`, `scripts/build_addin.ps1`).
2. Add source-specific live parity profiles and tolerances (separate from synthetic baseline).
3. Run performance tests with expected production volumes and record runtime baselines.
4. Introduce warning trend thresholds (reporting first, gating later if needed).
