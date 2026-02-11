Development Workflow

Source of truth
- `src/vba/**` exported modules/classes
- `config/**` JSON configs

Export / import VBA
- Use `scripts/export_vba.ps1` and `scripts/import_vba.ps1` as stubs.
- In practice, many teams use Rubberduck or similar tooling to export/import modules.
- Keep the workbook binary out of git; commit only text modules/configs/docs.

Build artifacts
- Build output (e.g., `.xlam`) should live in `/dist` and is not committed.

Version bump
- Update `src/vba/modules/modVersion.bas` before packaging a new add-in.
- Record notable changes in `docs/CHANGELOG.md`.

Regression harness (outside Excel modules)
- Use `scripts/run_regression.ps1` to run a repeatable smoke suite through Excel COM against `templates\\matcher_Dev.xlsm`.
- Default fixtures are expected under `C:\\Users\\clanphear\\Desktop\\Client Matcher Testing\\test docs`.
- Script runs `InitializeWorkbook`, launches ClientMatcher, loads internal data, and executes `PTC`, `PWM`, and `PRM` external runs.
- Use this before packaging to catch regressions without manual UI-only testing.
- Example:
  `powershell -ExecutionPolicy Bypass -File .\\scripts\\run_regression.ps1`

## Next Session Tasks (Pending)

These are tracked for the next working session only. Do not act on these yet.

1. Review `tbl_Log` noise level from CSV recovery warnings and decide whether to keep current detail limit or tune it.
2. Execute phase-1 parity checks: compare current match counts and match-reason distribution against historical baseline expectations.
3. Verify add-in runtime behavior in a clean Excel session (launcher entry, QAT launch, table creation, run completion).
4. Validate config path behavior for add-in usage (`config` beside add-in vs workbook path) and document the chosen standard.
5. Test expected row volume (< 5,000 rows internal and external) and capture any performance regressions.
6. Add a short troubleshooting section for common runtime errors (file lock, missing config, missing required headers, parser warnings).
7. Extend regression harness with configurable parity thresholds (warn-only drift checks, hard-fail on technical errors).
