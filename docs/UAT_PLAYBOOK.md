ClientMatcher UAT Playbook (Packaged Add-in)

Purpose
- Execute a formal, end-user-style UAT cycle on the packaged add-in.
- Capture decision-grade evidence and triage only high-severity defects in-session.

Session policy
- `ReviewRequired=True` is a controlled pass for this cycle.
- Fix Severity 1 and Severity 2 issues in-session.
- Log Severity 3 issues for next sprint.

Preflight
1. Confirm repo is clean and based on `main`.
2. Create a dedicated UAT branch (example: `uat-packaged-user-flow`).
3. Build packaged add-in using `docs/PACKAGING.md`.
4. Package name for this release: `dist\KCoeExO_ComparisonTool_ADD-IN.xlam`.
5. Place `config/` next to the packaged add-in.
6. Create UAT notes template:
   - `powershell -ExecutionPolicy Bypass -File .\scripts\new_uat_notes.ps1 -SessionLabel "packaged-manual"`
7. Confirm test files are available:
   - Internal: `KCoe_XO_dataPull_2026-02-02-1230.csv`
   - PTC: `Report Active Customers with Create Date and Address October 2025.csv`
   - PWM: `KCoe_XO_dataPull_PWM_2026-02-02-1342.csv`
   - PRM: `KCoe_XO_dataPull_PRM_2026-02-02-1231.csv`

Quick guardrail commands
1. `powershell -ExecutionPolicy Bypass -File .\scripts\verify_config_resolution.ps1`
2. `powershell -ExecutionPolicy Bypass -File .\scripts\run_uat_guardrails.ps1 -FixtureRoot "<live-folder>"`

Manual UAT scenarios
1. Happy path (`PTC`)
   - Steps:
     - Load internal file.
     - Select source `PTC` and external file.
     - Run.
   - Expected:
     - Launcher shows `Complete: <RunId>`.
     - `ReviewRequired` is `False`.
2. Review-required path (`PRM`)
   - Steps:
     - Select source `PRM` and run.
   - Expected:
     - Launcher shows `Complete (Review Required): <RunId>`.
     - `ReviewRequired` is `True`.
     - `ReviewFlagSummary` is populated.
3. Validation-stop path
   - Steps:
     - Use an external file missing required headers.
     - Run.
   - Expected:
     - Run stops with clear user-facing message.
4. Malformed CSV path (`PWM malformed`)
   - Steps:
     - Use malformed PWM input.
   - Expected:
     - Run completes.
     - Importer warnings appear.
     - No run-level error.
5. Config behavior path
   - Steps:
     - Test add-in config present.
     - Test add-in config missing + workbook fallback.
     - Test both missing.
   - Expected:
     - Behavior matches `docs/INSTALL.md` and `docs/TROUBLESHOOTING.md`.

Evidence required
1. Launcher status screenshot for each scenario.
2. `tbl_RunHistory` row with run-review columns.
3. `tbl_Log` filtered by each run id.
4. `dist/regression-summary.csv` and copied UAT artifact snapshot.
5. Operator notes on confusion/friction.

Severity triage rubric
1. Severity 1
   - Incorrect output, integrity failure, or runtime crash.
2. Severity 2
   - Operator blocked from completing required workflow.
3. Severity 3
   - Workflow is confusing but still executable.

Closeout checklist
1. Record outcomes for all five scenarios.
2. Apply fixes only for Severity 1/2 and re-test impacted scenarios.
3. Update `docs/DEVELOPMENT.md` with UAT outcomes and residual backlog.
4. Update `docs/TROUBLESHOOTING.md` for new operator issues.
5. Commit evidence-linked documentation and defect decisions.
