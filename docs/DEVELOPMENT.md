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

1. Data-integrity review flags are persisted per run (`ReviewRequired`, `ReviewFlagCount`, `ReviewFlagSummary` in `tbl_RunHistory`).
2. Duplicate `SourceId|RecordId` rows with different normalized fingerprints are disambiguated using deterministic stable keys:
   `SourceId|RecordId|DUP|<hash>`.
3. Identity collisions now trigger review-required status while still allowing run completion/output generation.
4. Match-output enrichment and baseline linkage now treat stable key as authoritative; `RecordId` fallback is used only when stable key is blank and is logged.
5. Launcher run status now surfaces review-required completion and a run review panel (`Last Run Id`, `Review Required`, `Review Summary`).
6. Regression harness parity supports matched-count ranges (`expected_matched_count_min/max`) and baseline labeling in output.
7. Regression summary now includes run review metadata and baseline traceability (`ReviewRequired`, `ReviewFlagCount`, `ReviewFlagSummary`, `BaselineLabel`).
8. Synthetic baseline upgraded to labeled/range-capable schema:
   `tests/fixtures/synthetic/parity-baseline.json`.
9. Live baseline profile path added:
   `tests/fixtures/live-golden/parity-baseline-live.json`.
10. Live baseline template generator added:
    `powershell -ExecutionPolicy Bypass -File .\\scripts\\build_live_baseline_template.ps1`
11. Live baseline calibration script added:
    `powershell -ExecutionPolicy Bypass -File .\\scripts\\calibrate_live_baseline.ps1`

## Verification Commands

1. Synthetic regression:
   `powershell -ExecutionPolicy Bypass -File .\\scripts\\run_regression.ps1`
2. Synthetic regression with parity:
   `powershell -ExecutionPolicy Bypass -File .\\scripts\\run_regression.ps1 -EnableParityChecks`
3. Live smoke with explicit file names:
   `powershell -ExecutionPolicy Bypass -File .\\scripts\\run_regression.ps1 -FixtureRoot "<folder>" -InternalFileName "<internal.csv>" -PtcFileName "<ptc.csv>" -PwmFileName "<pwm.csv>" -PrmFileName "<prm.csv>" -EnableParityChecks -ParityBaselinePath ".\\tests\\fixtures\\live-golden\\parity-baseline-live.json"`
4. Config resolution verification:
   `powershell -ExecutionPolicy Bypass -File .\\scripts\\verify_config_resolution.ps1`
5. UAT guardrail bundle (config + live regression + evidence snapshot):
   `powershell -ExecutionPolicy Bypass -File .\\scripts\\run_uat_guardrails.ps1`
6. UAT notes template:
   `powershell -ExecutionPolicy Bypass -File .\\scripts\\new_uat_notes.ps1 -SessionLabel "packaged-flow"`

## Live Baseline Calibration Workflow

1. Run live regression with parity enabled so `dist\\regression-summary.csv` contains current observations.
2. Calibrate baseline from the latest summary:
   `powershell -ExecutionPolicy Bypass -File .\\scripts\\calibrate_live_baseline.ps1 -ReportPath ".\\dist\\regression-summary.csv" -OutputPath ".\\tests\\fixtures\\live-golden\\parity-baseline-live.json" -MatchedCountPaddingPercent 25`
3. Re-run live regression using the calibrated baseline and review parity warnings.
4. Commit baseline changes only after business-owner review.

## Next Session Plan (Formal UAT)

Objective
- Run ClientMatcher as an end user would in a clean desktop flow and capture usability/process defects before new feature work.

Guardrails
- Freeze `main` for the UAT cycle (no feature changes during testing).
- Use add-in/workbook paths that mirror real user setup.
- Treat `ReviewRequired=True` as a controlled integrity signal, not a silent pass.
- Use `docs/UAT_PLAYBOOK.md` as the required execution script for this cycle.

UAT Scenarios
1. Happy path: load internal file, select source + external file, run, confirm `Complete`.
2. Review-required path: run a known collision-prone source (PRM) and confirm `Complete (Review Required)` plus clear next action.
3. Validation-stop path: missing required external columns should stop run with user-facing guidance.
4. Malformed CSV path: run should complete with importer warnings and no hard failure.
5. Config-path path: add-in config present, add-in missing with workbook fallback, and missing-both behavior.

Evidence To Capture
- Run status text on launcher (`Complete`, `Complete (Review Required)`, stopped states).
- `dist/regression-summary.csv` from harness runs.
- `tbl_RunHistory` review columns and `tbl_Log` filtered by run id.
- Operator friction notes (where user hesitates or needs undocumented steps).
- UAT evidence folder under `dist\\uat\\<timestamp>` from `run_uat_guardrails.ps1`.

Defect Buckets For Triage
1. Workflow confusion (UI wording, unclear next action).
2. Data integrity risk (wrong linkage, review flags missing/unexpected).
3. Operational friction (install/config/path/manual steps that are too brittle).

Exit Criteria
1. UAT script is executable end-to-end without dev-only workarounds.
2. `ReviewRequired` behavior is understandable and actionable by operators.
3. Any blocker defects are either fixed or explicitly accepted with mitigation.
4. Decision recorded for next sprint focus: UI/UX fixes vs warning-trend/performance work.

## Next Backlog

1. Execute formal UAT cycle using the scenarios/criteria above.
2. Implement high-priority UAT fixes (likely launcher clarity + operator guidance).
3. Automate VBA export/import/build/sign scripts (replace placeholders in `scripts/export_vba.ps1`, `scripts/import_vba.ps1`, `scripts/build_addin.ps1`).
4. Add an independent secondary UAT pass by a non-builder operator.
5. Run performance tests with expected production volumes and capture runtime baselines.
6. Add warning-trend thresholds (reporting first, optional gating later).
