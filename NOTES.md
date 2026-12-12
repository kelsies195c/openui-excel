# Notes

Things this build could not verify, and what was done instead.

## Excel on the web (verified 2026-12-12)

The add-in was sideloaded into Excel on the web (ExcelApi up to 1.17 reported) from the Vite dev server over HTTPS, and the three demos were played and edited by hand-driven clicks and typing.

Verified in a real workbook:

- All three demos stream onto the sheet and the pane says done with its buttons enabled. SaaS 3.1 s, Sales 2.0 s, Budget 2.7 s (each was 40 s or more before frames were batched; SaaS never finished).
- Each frame is one `Excel.run` with one `sync`, about 80–200 ms on the web. The reset at the start of a demo takes 0.4–3 s.
- `showGridlines = false` (read back as `false`, no gridlines on screen).
- Excel Tables with `$` and `%` column formats. The totals row was first Excel's own (`showTotals`); Excel on the web refuses `showTotals` whenever a merged range sits below the table, so it is now plain cells under the table with `SUBTOTAL(109, …)` for the columns that add up.
- Line, column, and doughnut charts bound to the hidden `_openui_data` sheet, with `$` axes from the source number format.
- The data-validation dropdown: picking "West" from the list redraws both charts and the table. Typing "Last 90 days" into the SaaS period cell refetches the metrics.
- Typing into an Input cell fires `worksheet.onChanged`. The store updates, the formulas Excel already recalculated stay, and the metric's number format follows the new value.
- Excel calculating the transpiled formulas: `=(I4/E4)` for runway, `=(A4*6500)` for payroll, and chart sources such as `=(Sheet1!I4-(Sheet1!E4*5))`. Changing E4 from the API alone gave runway 6 without the add-in drawing.
- A Button cell: selecting "Reset inputs" runs `@Reset`, redraws, and moves the selection back to A1.
- Every demo and prompt draws on its own new sheet; a redraw deletes only that sheet's `OpenUI_*` tables and charts and clears its recorded region.
- The add-in's own writes fire `onChanged` with `triggerSource = "ThisLocalAddin"`. They are ignored.

Not verified in a real workbook:

- (Now verified, see STATUS.md: a real refusal, `Table.showTotals` under a merge, was reproduced and fixed, and the session redraws from scratch after any refusal.)
- Excel on Windows or Mac, and the `manifest.xml` sideload from a hosted origin (the test used the localhost dev server).

The fake workbook in `test/fake-excel.ts` was updated with what Excel did: the default totals row, `getItem` failing at `sync` for a missing sheet or chart, `onChanged` for the add-in's own writes, `setData` on an existing chart.

## HTTPS and certificates

`office-addin-dev-certs install` was not run. The task forbids it because it installs a system CA. The dev server is Vite over plain HTTP. HTTPS is documented in the README as an origin you already trust, GitHub Pages, or `openui-excel.pages.dev`. Nothing was deployed.

## The model (earlier note; live calls were made later, see STATUS.md)

No live chat-completion call was made. There is no API key in the repo, and tests must not use the network. `test/stream.test.ts` feeds a recorded SSE body to the same reader the pane uses, checks that a retry is requested only when an error has both `message` and `hint`, and checks that one `mergeStatements` patch updates the fake sheet.

## lang-core warning during conformance

Evaluating a `Query` prints `[openui] Unexpected unmapped Comp node: Query`. It comes from lang-core, the fixture still passes, and the renderer check still passes. It is not treated as a failure.

## Verified later (TASK2, 2026-12-12)

- Live model through the same-origin proxy: three prompts and several follow-ups, timings in STATUS.md.
- Bar, column, line, area, pie and doughnut charts were all drawn (the tour reads back all six). Pie and doughnut slices take the theme series colours.
- `@OpenUrl` was checked with `openBrowserWindow` stubbed, so no browser window opened. `@ToAssistant` fired a model turn from a cell click; the model's reply was a no-change patch once and a correct patch when asked directly, so that path depends on the model.
- Still not tried: Excel on Windows or Mac, a hosted sideload, the Cloudflare Worker (written, bundles with esbuild, never run).
- The Chrome profile and certificate used for the rig hold a Microsoft session. Delete them when the work is done.
