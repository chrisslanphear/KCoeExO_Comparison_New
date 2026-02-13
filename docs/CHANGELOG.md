Changelog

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
