ClientMatcher Architecture

Overview
- Entry points: `LaunchClientMatcher`, `InitializeWorkbook`, `RunAndWriteOutputs`.
- Primary UI: `ClientMatcher_Launcher` worksheet (no UserForms).
- Core engine: import > normalize > key build > match > write outputs.
- Storage seam: `RunStoreWorkbook` hides table I/O behind methods.

Data flow
1. Load config and header synonyms.
2. Import external file (CSV or XLSX) to array.
3. Read internal table (ListObject) to array.
4. Normalize fields and build keys.
5. Match (exact-first, optional fuzzy).
6. Write results and run history to canonical tables.

Validation and defaults
- RunSpec is validated (missing table/source/file stops the run).
- Required external columns stop the run and show a user-friendly message.
- Internal missing fields produce warnings in `tbl_Log` but do not stop the run.
- Mode defaults to `EXACT` when not specified.

Launcher UI
- `InitializeWorkbook` creates/refreshes the launcher sheet.
- Users select Internal Table, SourceId, external file, and mode, then click Run.
- Launcher shows a run-review panel (`Last Run Id`, `Review Required`, `Review Summary`) fed from latest `tbl_RunHistory`.

Internal file import
- Users load monthly internal data from a CSV or XLSX file.
- Internal data is stored in a visible sheet (`ClientMatcher_Internal`) for audit purposes.
- A temp table (`tbl_InternalImported`) is created each run and used as the internal source.
- Run history includes internal file name and timestamp.

External sources (ExOs)
- Each ExO is represented by a SourceId and a config file in `config/sources`.
- One config per ExO is updated over time as formats change.

Table schemas
tbl_MatchResults
- RunId
- InternalSourceId, InternalRecordId, InternalStableRowKey, InternalName, InternalAddress, InternalCity, InternalState, InternalZip5, InternalTaxIdMasked
- ExternalSourceId, ExternalRecordId, ExternalStableRowKey, ExternalName, ExternalAddress, ExternalCity, ExternalState, ExternalZip5, ExternalTaxIdMasked
- MatchReason, MatchScore, KeysUsed, IsPrimaryMatch, Notes

tbl_RunHistory
- RunId, RunTimestamp
- InternalTableName, ExternalSourceId, ExternalFileName
- InternalCount, ExternalCount
- MatchedCount, AmbiguousCount, NoMatchCount
- DurationSeconds, Mode
- ReviewRequired, ReviewFlagCount, ReviewFlagSummary

tbl_Baseline
- InternalCombinedKey, ExternalSourceId
- LastRunId, LastRunTimestamp
- LastMatchStatus, LastMatchReason, LastMatchScore

tbl_Log
- Timestamp, Level, Component, Message, Details, RunId

Assumptions
- Internal table headers are discoverable via global header synonyms.
- CSV parsing supports RFC-style quoting, malformed-row recovery, and warning logs.
- Tax ID is optional and masked; raw digits never write to sheets.
- Duplicate source identifiers are disambiguated into deterministic stable keys and surfaced as review-required run flags.
