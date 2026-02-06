Add a Data Source (JSON Config)

Steps
1. Copy an existing config in `config/sources/` and rename it to the ExO ID (e.g., `PTC.json`).
2. Update `SourceId`, `DisplayName`, and `FileSpec` to match the incoming file.
3. Map columns in `ColumnMapping` using `SourceHeaders`.
4. Add `FieldOverrides` if the source should always tag `ServiceType` or `SourceSystem`.
5. Test by running `LaunchClientMatcher` and selecting the new `SourceId`.

Validation checklist
- Headers normalize correctly (uppercase + trim + A–Z/0–9 only).
- Required fields are present and mapped.
- Tax ID never writes raw values to output tables.
- Match results appear in `tbl_MatchResults` and run metadata in `tbl_RunHistory`.

Validation behavior
- If required columns are missing, the run stops immediately.
- A friendly message is shown to the user with the missing fields.
- The details are logged to `tbl_Log` for support review.

Internal data requirements
- Internal data must include: ClientName, Address1, City, State, Zip.
- Internal data is loaded from CSV/XLSX via the launcher.

ExO naming
- Use one config per ExO and update mappings as formats change.
- SourceId should match the ExO ID used in audit documentation (e.g., `PTC`, `PWM`, `PRM`).
