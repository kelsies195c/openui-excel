# Status

All seven phases are in the tree. Nothing is blocked. The sheet path is verified with the fake workbook. A real Excel is still required for the items in [NOTES.md](NOTES.md).

## Phases

| Phase | What works |
| --- | --- |
| 1. Scaffold | Vite, TypeScript, Vitest, Office.js types, lang-core, zod, `manifest.xml`, task pane shell. |
| 2. Library | The 12 fixture components plus `Chart` and `Sheet`, generated `src/library/system-prompt.txt`, conformance through lang-core. |
| 3. Renderer | Tree to operations, 12-column layout, theme, op diff. Tests cover zero overlap and stable streaming. |
| 4. Apply and preview | Fake workbook, one `Excel.run` per frame, HTML and PNG previews for the three demos. |
| 5. State | Input and Select write back into the store, buttons run from selection and then move to `M1`, demo tools and `read_range`, formula transpiler. |
| 6. Task pane | Prompt, endpoint settings in `localStorage`, three demo buttons, live program view, model stream with one self-heal retry. The page was clicked through in a headless browser: Budget and Sales fill the stream, and Draw without a key asks for one. |
| 7. README | Judge sideload, dev setup, architecture, component map, conformance, limits. |

## Conformance

`npm run conformance`

| Area | Pass | Fail |
| --- | --- | --- |
| actions | 10 | 0 |
| editing | 5 | 0 |
| entry | 7 | 0 |
| errors | 12 | 0 |
| evaluation | 9 | 0 |
| grammar | 7 | 0 |
| state | 5 | 0 |
| streaming | 4 | 0 |
| total | 59 | 0 |
| renderer | 55 | 0 |

lang-core also prints `Unexpected unmapped Comp node: Query`. See NOTES.md. The run exits 0.

## Tests

`npm test` — 7 files, 24 tests, all passing. `npm run typecheck` passes. `npm run build` writes `dist/`.

## Preview PNGs

- `preview/saas.png`
- `preview/sales.png`
- `preview/budget.png`

The matching HTML grids are `preview/saas.html`, `preview/sales.html`, and `preview/budget.html`.

## Still needs a real Excel

Charts, Table chrome, validation dropdowns, gridlines off, a person editing a cell, Excel calculating formulas, and the Insert → Add-ins sideload. Details are in NOTES.md.

## Commands

```bash
npm install --no-audit --no-fund
npm run typecheck
npm test
npm run conformance
npm run preview
npm run dev
npm run build
```

One demo: `npm run preview -- sales`.

Sideload origin, then rebuild the manifest and the static files:

```bash
OPENUI_SOURCE_LOCATION=https://openui-excel.pages.dev npm run build
```

Default origin: `https://localhost:3000`.
