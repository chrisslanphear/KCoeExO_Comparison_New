ClientMatcher (KCoeExO_Comparison)

ClientMatcher is an Excel desktop add-in that imports external client lists, normalizes them, and matches against an internal client list table in the active workbook.

Quick start
1. Add a Trusted Location (see `docs/INSTALL.md`).
2. Open `templates\matcher_Dev.xlsm` (development) or `dist\KCoeExO_ComparisonTool_ADD-IN.xlam` (packaged) and run `InitializeWorkbook`.
3. Open the launcher without Macro dialog: `ClientMatcher` menu -> `Initialize + Open Launcher` (or press `Ctrl+Shift+M` for open-only).
4. Use the `ClientMatcher_Launcher` to load internal monthly data, select an ExO source, and choose the external file.
5. Click Run and review results in `tbl_MatchResults`.
6. If status shows `Complete (Review Required)`, click `Review Last Run` in the launcher before using outputs.
7. Use `Reset` to clear launcher inputs/status for the next run without deleting run history.

Packaging
- See `docs/PACKAGING.md` for add-in packaging and update steps.
- See `docs/TROUBLESHOOTING.md` for runtime and regression harness troubleshooting.
- See `docs/UAT_PLAYBOOK.md` for formal packaged add-in UAT execution.

Repo layout
- `src/vba/` exported VBA modules and classes (source of truth)
- `config/` JSON configs (source of truth)
- `docs/` documentation
- `dist/` build artifacts (not committed)
