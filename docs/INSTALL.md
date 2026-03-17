Install (Excel Desktop, Windows)

1. Sync the shared folder (SharePoint/OneDrive) locally so the add-in path is stable.
2. In Excel: File > Options > Trust Center > Trust Center Settings > Trusted Locations.
3. Add the synced folder as a Trusted Location.
4. Open the `KCoeExO_ComparisonTool_ADD-IN.xlam` from that folder and enable macros.
5. In the same Excel instance, open a normal workbook and use `ClientMatcher` menu -> `Initialize + Open Launcher`.

Notes
- This add-in assumes a user-managed Trusted Location; do not rely on IT/GPO being available.
- The add-in reads configs from `config` next to the add-in (`ThisWorkbook`) by default.
- If add-in-side config is missing, it falls back to `config` next to the active workbook.
- A custom config path can still be supplied through `RunSpec.ConfigRootPath` for admin/testing use.
- For mixed rollout, pilot users can run from a local trusted folder first, then move to a shared synced path.
- Non-technical users should start with the `ClientMatcher_Launcher` sheet and follow its steps.
- Users can open the launcher with `Ctrl+Shift+M` (open-only) after the add-in is loaded.
- If launcher status shows `Complete (Review Required)`, users should click `Review Last Run` before using outputs.
- `Reset` clears only launcher input/status cells and does not delete run history, baseline, results, or logs.
- Monthly internal data should be loaded via the launcher using a CSV or XLSX file.

Packaging
- See `docs/PACKAGING.md` for add-in packaging and update steps.
- For scripted config-resolution validation in development, run `scripts/verify_config_resolution.ps1`.
