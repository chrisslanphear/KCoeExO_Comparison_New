Changelog

2026-02-23
- Standardized packaged artifact naming in docs to `KCoeExO_ComparisonTool_ADD-IN.xlam`.
- Updated packaging docs to reference `templates\matcher_Dev.xlsm` as the template source.
- Added explicit packaged-file verification and UAT notes-template preflight guidance.
- Added add-in startup UX hooks (`Auto_Open`) to expose no-macro-dialog launcher entry points (`ClientMatcher` menu and `Ctrl+Shift+M`).
- Added launcher UX simplification controls: `Review Last Run`, `Reset`, and explicit next-action guidance when review is required.

2026-02-04
- Phase 2 build: core engine, configs, workbook tables, and docs.

2026-02-06
- Added internal file import workflow and ExO-specific source configs.
- Introduced launcher UI polish and version label.
- Added packaging guidance for add-in distribution.

2026-02-13
- Hardened regression harness parity checks to use run-history match metrics and reason-distribution drift (warn-only parity gate).
- Added deterministic stable row keys and propagated them into match output linkage.
- Switched config resolution to add-in-centric default with workbook fallback only when add-in config is missing.
- Improved run-level warning traceability by threading RunId through engine/import logs.
- Added direct file-name parameterization for live smoke runs in `scripts/run_regression.ps1`.
- Added warning observability output (`WarnCountByComponent`, `TopWarnings`) to regression summary reports.
- Added `scripts/verify_config_resolution.ps1` for scripted config-resolution checks.
- Added `docs/TROUBLESHOOTING.md` with operator guidance for runtime and harness issues.
- Added run-level review flags (`ReviewRequired`, `ReviewFlagCount`, `ReviewFlagSummary`) to `RunSummary`, `tbl_RunHistory`, launcher status, and regression reporting.
- Hardened identity handling for duplicate `SourceId|RecordId` rows by generating deterministic disambiguated stable keys (`...|DUP|<hash>`) and logging mappings.
- Removed enrichment/baseline reliance on raw `RecordId` when stable keys are present; `RecordId` fallback now occurs only for blank stable keys and is explicitly logged.
- Extended parity baseline schema with labels and matched-count ranges (`expected_matched_count_min/max`) and added baseline label traceability in regression output.
- Added live baseline assets: `tests/fixtures/live-golden/parity-baseline-live.json` and `scripts/build_live_baseline_template.ps1`.
- Added observed reason-distribution export fields (`ReasonCountTotal`, `ObservedReasonDistribution`) to regression summary output for baseline calibration traceability.
- Added `scripts/calibrate_live_baseline.ps1` to generate/update live baseline ranges and reason distributions from `dist/regression-summary.csv`.
- Added `docs/UAT_PLAYBOOK.md` to formalize packaged add-in UAT execution, evidence capture, and triage severity policy.
- Added `scripts/run_uat_guardrails.ps1` to run config verification + live regression and snapshot evidence into `dist/uat/<timestamp>`.
- Added `scripts/new_uat_notes.ps1` to generate a structured UAT notes template per session.
