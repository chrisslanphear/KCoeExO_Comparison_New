ClientMatcher Packaging

Goal
- Produce a clean add-in (`.xlam`) and a config folder for distribution.

Packaging checklist
1. Open the master template workbook (`templates\matcher_Dev.xlsm`).
2. Verify all modules/classes match `src/vba/**`.
3. Save As -> Excel Add-in (*.xlam) to `dist\KCoeExO_ComparisonTool_ADD-IN.xlam`.
4. Copy the `config/` folder into the same directory as the add-in (or a known path).
5. Verify packaged files:
   - `dist\KCoeExO_ComparisonTool_ADD-IN.xlam`
   - `dist\config\header_synonyms.json`
   - `dist\config\sources\PTC.json`
   - `dist\config\sources\PWM.json`
   - `dist\config\sources\PRM.json`

Versioning
1. Update `src/vba/modules/modVersion.bas` with the new version number.
2. Rebuild the add-in so the launcher displays the updated version.

Release checklist (non-technical)
1. Close Excel.
2. Replace the `.xlam` file in the shared location.
3. Replace the `config/` folder if any ExO mappings changed.
4. Reopen Excel and confirm the version in the launcher.
5. Run a small test file and confirm `tbl_RunHistory` logs the internal file.

Update workflow
1. Replace the `.xlam` file in the shared folder.
2. Replace the `config/` folder if mappings changed.
3. Users close and reopen Excel.

Notes
- Keep the `config/` folder outside the add-in so changes don't require recompiling.
- Do not commit `.xlam` files to git.

