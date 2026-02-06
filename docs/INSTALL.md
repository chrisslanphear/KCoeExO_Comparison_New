Install (Excel Desktop, Windows)

1. Sync the shared folder (SharePoint/OneDrive) locally so the add-in path is stable.
2. In Excel: File > Options > Trust Center > Trust Center Settings > Trusted Locations.
3. Add the synced folder as a Trusted Location.
4. Open the `ClientMatcher.xlam` from that folder and enable macros.

Notes
- This add-in assumes a user-managed Trusted Location; do not rely on IT/GPO being available.
- The add-in reads configs from a `config` folder next to the workbook or add-in unless a custom path is provided in `RunSpec.ConfigRootPath`.
- Non-technical users should start with the `ClientMatcher_Launcher` sheet and follow its steps.
- Monthly internal data should be loaded via the launcher using a CSV or XLSX file.

Packaging
- See `docs/PACKAGING.md` for add-in packaging and update steps.
