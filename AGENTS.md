# AGENTS.md
reply in chinese default

Small TypeScript CLI + library (`table-transform`) for converting tabular data between md/csv/tsv/txt/xlsx/json.

## Layout
- `src/core.ts` — all read/write/convert logic and the public library API (`package.json` `main`/`types` point to `dist/core.*`).
- `src/cli.ts` — hand-rolled argv parser; calls `core.ts`. No CLI framework.
- `src/test.ts` — scratch-style manual test runner, **not** an automated suite. Individual tests are enabled by commenting/uncommenting calls at the bottom (currently `test_convert_2`, `test_newline`, `test_txt_file`, `test_list_sheet_names`, `test_filter_fields`).
- `bin.js` — shebang wrapper that requires `./dist/cli`, so run `npm run build` before invoking `node bin.js` or the CLI locally. CLI input can also be a Google Sheets URL (public sheets need no credentials; private sheets use `--google-credentials` or `GOOGLE_APPLICATION_CREDENTIALS`); direct `.xlsx` output saves the downloaded workbook, otherwise it is converted through the normal pipeline using a temp file.
- `res/` — sample fixtures and generated outputs. Many outputs and `res/*.xlsx` are gitignored; some functions in `src/test.ts` reference missing fixtures (`res/Attendance.xlsx`, `res/data.*`) and will fail unless present.
- `download_google_sheet` in `src/core.ts` is the only async library API; it signs a service-account JWT with Node `crypto`, exchanges it for a Drive token, and saves a local `.xlsx`. Credentials come from `service_account_file` or `GOOGLE_APPLICATION_CREDENTIALS`; the sheet must be shared with the service account's `client_email` and Drive API enabled. Native Google Sheets use Drive API `files.export`; uploaded Office files (which appear under `/spreadsheets/d/<id>` URLs but have xlsx mimeType) hit a 403 `Export only supports Docs Editors files` and fall back to `files.get?alt=media`. When no credentials are provided it falls back to Google's public `/export?format=xlsx` endpoint, so public sheets work without a service account.

## Commands
- `npm test` runs only `tsc --noEmit` (typecheck). It does **not** execute `src/test.ts`.
- `npx ts-node src/test.ts` runs the currently enabled manual tests. Tests overwrite files under `res/` (mostly gitignored).
- `npm run build` cleans `dist` and `tsconfig.tsbuildinfo`, compiles with `tsc -p .`, then deletes `dist/test.*` so the scratch test is excluded from the package.
- `npm run dev` = `tsc -p . --watch`.

## Quirks worth knowing
- stdout output is simulated by rewriting `/dev/stdout` to `/dev/stdout.<format>` so extension-based writers work in `write_file`; `core.ts` special-cases paths starting with `/dev/stdout`. When no output is given, CLI defaults to `txt` format despite help text saying markdown.
- Multi-sheet/multi-table output to a real file is split as `{basename}-{sheet-name}.{ext}`. Multi-table markdown sheets are named `{file-basename}-1`, `-2`, … unless there is a single table.
- `write_file` for multi-sheet xlsx writes all sheets to one workbook; other formats split.
- Trimming (`trim_string`, `trim_rows`, `trim_cols`) defaults to `true` in both CLI and library. `fields` and `exclude_fields` are mutually exclusive; filtering is applied in `read_file` after format-specific parsing. `.tsv` defaults to tab separator; `.csv` auto-detects `,` vs `\t` by column count.
- xlsx uses `@e965/xlsx` (SheetJS fork), not `xlsx`. CSV parsing/serialization uses `@beenotung/tslib/csv`.
- `txt` format targets SQLite `.mode table` ASCII boxes; multiline cells are escaped as `\n` (and `\t`, `\r`, `\\`). Writer variable names `left`/`right` are visually inverted: numbers end up right-aligned, text left-aligned.
- TypeScript is `strict`, CommonJS, target es2022; no lint/format config exists.
