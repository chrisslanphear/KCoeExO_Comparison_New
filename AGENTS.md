ClientMatcher Agent Notes

- This repo is VBA-first. Source of truth lives in `src/vba/**` and `config/**`.
- Do not commit Excel binaries (`.xlam`, `.xlsm`, `.xlsx`). Use `/dist` for build artifacts only.
- Prefer array/bulk read/writes; avoid cell-by-cell loops.
- Tax ID handling: never write raw values to sheets; use masked and last4 only.
- Matching is exact-first with optional fuzzy, and must stay behind the workbook storage seam.
