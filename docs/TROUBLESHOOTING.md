ClientMatcher Troubleshooting

Regression Harness

1. Fixture file not found
- Symptom: `Internal fixture file not found` or `External fixture file (...) not found`.
- Cause: `run_regression.ps1` cannot locate one or more fixture files in `-FixtureRoot`.
- Action:
  - Verify `-FixtureRoot` points to the correct folder.
  - If using live files, pass explicit names with:
    - `-InternalFileName`
    - `-PtcFileName`
    - `-PwmFileName`
    - `-PrmFileName`

2. Run completes but `MatchedCountForRun = 0`
- Symptom: run status is complete, but matches are zero.
- Cause: data quality, normalization mismatch, source mapping mismatch, or expected outcome for sparse/non-overlapping datasets.
- Action:
  - Confirm source config mapping in `config/sources/*.json`.
  - Check `tbl_MatchResults` reason distribution (`NO_MATCH`, exact reason mix).
  - Treat as parity drift signal, not automatic harness failure (current policy).

2a. Run completes with `Review Required`
- Symptom: launcher shows `Complete (Review Required): <RunId>` and/or regression output shows `ReviewRequired = True`.
- Cause: critical identity integrity signal (for example duplicate `SourceId|RecordId` with conflicting normalized identity, or stable-key collision handling).
- Action:
  - Filter `tbl_Log` by the run id.
  - Start with `Component = Identity` entries.
  - Review `ReviewFlagSummary` in `tbl_RunHistory` and validate affected rows before downstream use.

3. Warning spikes (for example PRM warnings)
- Symptom: high `WarnCount` while `ErrorCount = 0`.
- Cause: recoverable parser/header conditions or source-specific data quirks.
- Action:
  - Review `WarnCountByComponent` and `TopWarnings` columns in `dist/regression-summary.csv`.
  - Filter `tbl_Log` by run id and inspect repeated warning patterns.
  - Raise issue only if warning trend changes materially release-over-release.

3a. Live parity drift warnings
- Symptom: run passes, but `MatchedCountDriftPercent` or `ReasonDistributionDriftPercent` is elevated.
- Cause: observed live behavior moved outside pinned baseline tolerances/ranges.
- Action:
  - Confirm the baseline file in use (`BaselineLabel` and `-ParityBaselinePath`).
  - For live runs, use `tests/fixtures/live-golden/parity-baseline-live.json`.
  - Update ranges/distributions only after approved baseline review.

4. Malformed CSV behavior
- Symptom: malformed scenario logs `ImporterCsv` warnings.
- Expected behavior: non-blocking run with warning delta (`ImporterWarnDelta > 0`), no run-level errors.
- Action: if malformed scenario does not generate importer warnings, treat as regression.

Config Resolution

5. Missing config
- Symptom: warning/message that config folder or source config was not found.
- Resolution order:
  - `RunSpec.ConfigRootPath` (if explicitly supplied)
  - `config` next to add-in (`ThisWorkbook`)
  - `config` next to active workbook (`ActiveWorkbook`) only if add-in config is missing
- Action:
  - Place `config` beside add-in for normal user operation.
  - Use `RunSpec.ConfigRootPath` only for admin/testing overrides.

6. Verify config fallback behavior
- Run:
  - `powershell -ExecutionPolicy Bypass -File .\scripts\verify_config_resolution.ps1`
- Expected: all scenarios pass (add-in preferred, workbook fallback, explicit override honored).

7. Build/update live baseline template
- Run:
  - `powershell -ExecutionPolicy Bypass -File .\scripts\build_live_baseline_template.ps1`
- Expected: `tests/fixtures/live-golden/parity-baseline-live.json` (or provided output path) is created with the required schema.

8. Calibrate live baseline from latest run summary
- Run:
  - `powershell -ExecutionPolicy Bypass -File .\scripts\calibrate_live_baseline.ps1 -ReportPath ".\dist\regression-summary.csv" -OutputPath ".\tests\fixtures\live-golden\parity-baseline-live.json"`
- Default behavior excludes rows where `ReviewRequired=True`.
- If calibration should include flagged runs:
  - add `-IncludeReviewRequired`
