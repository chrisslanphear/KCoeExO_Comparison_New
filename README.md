ClientMatcher (KCoeExO_Comparison)

ClientMatcher is an Excel desktop add-in that imports external client lists, normalizes them, and matches against an internal client list table in the active workbook.

Quick start
1. Add a Trusted Location (see `docs/INSTALL.md`).
2. Open the master template or add-in and run `InitializeWorkbook`.
3. Use the `ClientMatcher_Launcher` to load internal monthly data, select an ExO source, and choose the external file.
4. Click Run and review results in `tbl_MatchResults`.
5. If status shows `Complete (Review Required)`, inspect `tbl_Log` for the run id before using outputs.

Packaging
- See `docs/PACKAGING.md` for add-in packaging and update steps.
- See `docs/TROUBLESHOOTING.md` for runtime and regression harness troubleshooting.

Repo layout
- `src/vba/` exported VBA modules and classes (source of truth)
- `config/` JSON configs (source of truth)
- `docs/` documentation
- `dist/` build artifacts (not committed)
