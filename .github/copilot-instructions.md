# Copilot instructions for FormSheetMaker

## Build, test, and lint commands

- Install dependencies: `yarn install`
- Lint + format: `yarn check`
  (`biome check --write`, so this command edits files)
- Build GAS artifact: `yarn build`
  (runs `tsc`, bundles `src/app.ts` into `dist/app.js`, then copies `src/appsscript.json` into `dist/`)

## High-level architecture

- `src/app.ts` is the Google Apps Script entrypoint and contains trigger/UI-facing functions (`onOpen`, `ON_FORM_SUBMIT`, PDF URL generation helpers, key remapping).
- `src/modules/db.ts` provides thin wrappers around GAS Spreadsheet/Sheet APIs (`Spreadsheet`, `Sheet`) and is used by `replaceKeys` in `src/app.ts` to read question-key mappings from sheets.
- Build output is prepared for Apps Script runtime in `dist/`:
  - `rolldown.config.ts` bundles from `src/app.ts` to `dist/app.js`.
  - `rolldown-plugin-remove-export` removes ESM exports so GAS can invoke top-level functions.
  - `src/appsscript.json` is copied to `dist/appsscript.json` during build.
- `src/type.ts` defines ambient global type `PDFParams` used by `src/app.ts` without explicit imports.

## Key conventions specific to this repository

- Keep GAS-callable functions in `src/app.ts` as exports; the build step rewrites for GAS global invocation.
- Template substitution uses `{{key}}` placeholders in sheet cells. `replaceKeys` maps form question titles to embed keys via sheet `★質問キー設定` (`質問タイトル` -> `埋め込みキー`), and ignores rows where key is `"未入力"`.
- Runtime behavior depends on fixed Japanese sheet names and markers (for example `★設定`, `★質問キー設定`, `☆テンプレート`).
- TypeScript path aliases are active: `@/*` -> `src/*`, `~/*` -> project root.
