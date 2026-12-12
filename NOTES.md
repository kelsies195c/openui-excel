# Notes

Things this build could not verify, and what was done instead.

## No Excel on this machine

The applier, the event handlers, and the three demos run against `test/fake-excel.ts`. That fake records ranges, values, formulas, formats, merges, tables, charts, data validation, and selection and change events, and it implements `Excel.run`, `context.sync`, and `load`.

Not observed in a real workbook:

- chart position and series rendering
- Excel Table style and the totals row Excel itself draws
- the data-validation dropdown UI
- `showGridlines = false` on ExcelApi 1.8
- `worksheet.onChanged` fired by a person typing, rather than by the fake
- Excel calculating the formulas the transpiler writes (the fake stores the formula string; the number comes from lang-core)
- sideloading `manifest.xml` in Excel on the web

## HTTPS and certificates

`office-addin-dev-certs install` was not run. The task forbids it because it installs a system CA. The dev server is Vite over plain HTTP. HTTPS is documented in the README as an origin you already trust, GitHub Pages, or `openui-excel.pages.dev`. Nothing was deployed.

## The model

No live chat-completion call was made. There is no API key in the repo, and tests must not use the network. `test/stream.test.ts` feeds a recorded SSE body to the same reader the pane uses, checks that a retry is requested only when an error has both `message` and `hint`, and checks that one `mergeStatements` patch updates the fake sheet.

## lang-core warning during conformance

Evaluating a `Query` prints `[openui] Unexpected unmapped Comp node: Query`. It comes from lang-core, the fixture still passes, and the renderer check still passes. It is not treated as a failure.
