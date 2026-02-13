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
- Use this before packaging to catch regressions without manual UI-only testing.
- Example:
  `powershell -ExecutionPolicy Bypass -File .\\scripts\\run_regression.ps1`

## Active Implementation Checklist

Current branch scope: parity integrity, stable keys, add-in-centric config behavior, and run-level log traceability.

1. Replace parity checks in `scripts/run_regression.ps1` to use `MatchedCount` and reason-distribution drift, not raw match-results row count.
2. Keep parity drift warn-only (hybrid gate), while preserving hard-fail behavior for operational defects.
3. Add and maintain `tests/fixtures/synthetic/parity-baseline.json` as the parity expectation input (sanitized only).
4. Add deterministic stable row keys to records:
5. Use `SourceId|RecordId` when both are present.
6. Use `SourceId|GEN|<hash>` fallback from normalized identity fields when IDs are incomplete.
7. Propagate stable keys into match results and use them for output record lookup.
8. Log stable-key collisions as `WARN` with row/source context.
9. Make config lookup add-in-centric by default, with workbook fallback only when add-in config is missing.
10. Thread `RunId` through run-scoped warnings/errors (including CSV recovery logging where run context exists).
11. Narrow `.gitignore` so sanitized CSV fixtures can be tracked while generated CSV output remains ignored via `dist/`.

## Acceptance Gates

1. Regression harness output includes:
2. `MatchedCountForRun`, `AmbiguousCountForRun`, `NoMatchCountForRun`, `ReasonDistributionDriftPercent`, `ParityWarn`.
3. Normal scenarios (`PTC`, `PWM`, `PRM`) complete without hard failures.
4. Malformed scenario stays non-blocking and increases importer warning delta.
5. Run-level errors still fail the harness.
6. Parity drift creates warnings but does not hard-fail in hybrid mode.
7. Engine/import warnings for a run include non-empty `RunId`.
8. Config behavior is validated in three states:
9. add-in config present,
10. add-in config missing with workbook fallback,
11. neither present (clear blocking message).

## Future Backlog

1. Automate VBA export/import/build/sign scripts (replace placeholders in `scripts/export_vba.ps1`, `scripts/import_vba.ps1`, `scripts/build_addin.ps1`).
2. Add troubleshooting runbook entries for common runtime errors (file locks, missing config, missing required headers, parser warnings).
3. Run performance tests with expected production volumes and record runtime baselines.
4. Add per-source/per-scenario parity baselines from larger live-like sanitized datasets.
