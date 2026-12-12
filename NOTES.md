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
- Excel on Windows or Mac. (The sideload from the hosted origin was verified later, see STATUS.md.)

The fake workbook in `test/fake-excel.ts` was updated with what Excel did: the default totals row, `getItem` failing at `sync` for a missing sheet or chart, `onChanged` for the add-in's own writes, `setData` on an existing chart.

## HTTPS and certificates

`office-addin-dev-certs install` was not run. The task forbids it because it installs a system CA. The dev server is Vite over plain HTTP. HTTPS is documented in the README: an origin you already trust, or the hosted copy at `openui-excel.pages.dev`.

## The model (earlier note; live calls were made later, see STATUS.md)

No live chat-completion call was made. There is no API key in the repo, and tests must not use the network. `test/stream.test.ts` feeds a recorded SSE body to the same reader the pane uses, checks that a retry is requested only when an error has both `message` and `hint`, and checks that one `mergeStatements` patch updates the fake sheet.

## lang-core warning during conformance

Evaluating a `Query` prints `[openui] Unexpected unmapped Comp node: Query`. It comes from lang-core, the fixture still passes, and the renderer check still passes. It is not treated as a failure.

## Verified later (TASK2, 2026-12-12)

- Live model through the same-origin proxy: three prompts and several follow-ups, timings in STATUS.md.
- Bar, column, line, area, pie and doughnut charts were all drawn (the tour reads back all six). Pie and doughnut slices take the theme series colours.
- `@OpenUrl` was checked with `openBrowserWindow` stubbed, so no browser window opened. `@ToAssistant` fired a model turn from a cell click; the model's reply was a no-change patch once and a correct patch when asked directly, so that path depends on the model.
- Still not tried: Excel on Windows or Mac. The hosted sideload and the proxy running as the Pages `_worker.js` were verified afterwards (STATUS.md, Hosted sideload).
- The Chrome profile and certificate used for the rig hold a Microsoft session. Delete them when the work is done.

## Chart type changes in Excel on the web (checked 2026-12-12)

Probed on a scratch sheet with `Excel.run`, then deleted:

- On a fresh chart, changing the type and setting `valueAxis.minimum` in one batch worked for every pair tried (bar, line, area, column, pie, doughnut).
- The renderer's own sequence failed: a bar chart whose `categoryAxis.tickLabelPosition` had been set to `Low`, turned into a doughnut or a pie, then back into `BarClustered`, refuses `valueAxis.minimum` with `InvalidOperation`, even when the type change has synced first. The value axis is visible and reads back `minimum = null`. Line, area and column charts on the same path accept it.
- Going through `ColumnClustered` first (sync, then the target type, sync, then the axes) worked for all 24 paths from bar, line or area, through doughnut or pie, to bar, line, area or column.

The fake workbook refuses axis properties on a pie or doughnut, counts a type change only after a sync, and refuses `minimum` on a bar that came straight from a round chart, so `test/apply.test.ts` fails on the old order.

## Copilot in Excel, for the README comparison (checked 2026-12-12)

The "Why not just Copilot?" section and the comparison beat in the story video rest on these Microsoft pages. Nothing here was tried in a Copilot-licensed workbook.

- **License.** "Copilot in Excel requires one of the following": Microsoft 365 Personal or Family with an AI credits plan, Microsoft 365 Premium, a commercial Microsoft Copilot subscription, or a Copilot Chat-eligible Microsoft 365 / Office 365 business or enterprise subscription. All are paid plans; the page lists no free option. <https://support.microsoft.com/en-us/excel/frequently-asked-questions-about-copilot-in-excel>
- **Agent Mode on the web.** Generally available on Excel for the web since 2025-12-09 for a commercial Microsoft 365 Copilot license or Microsoft 365 Premium; Windows and Mac followed. <https://techcommunity.microsoft.com/blog/excelblog/agent-mode-in-excel-is-now-generally-available-on-excel-for-web/4476092>, <https://techcommunity.microsoft.com/blog/ExcelBlog/agent-mode-in-excel-is-now-generally-available-on-desktop/4457408>
- **Model.** "Copilot in Excel supports the latest Anthropic and OpenAI models." A picker in the pane defaults to Auto; the choice lasts for the session; switching needs a commercial Copilot or Microsoft 365 Premium subscription, and an admin must allow Anthropic for commercial tenants. The pages do not describe bringing your own model or endpoint. <https://support.microsoft.com/en-us/excel/choose-your-model-when-editing-with-copilot-in-excel>
- **What it does.** Edit mode "can edit your workbook directly": add, rename and delete sheets, modify cell values and ranges, generate data and formulas, create and edit charts, PivotTables and shapes, and "complex, multi-step tasks like reshaping data, merging sheets". Plan mode proposes a plan first; chat mode makes no changes. Edit mode works on Windows, Mac and the web. <https://support.microsoft.com/en-us/office/agent-mode-in-excel-a2fd6fe4-97ac-416b-b89a-22f4d1357c7a>
- **Your sheets.** Copilot's edits land in the workbook itself ("direct changes to your workbook"; "anyone with access to the file can see those changes"), with undo and version history. The pages do not limit it to sheets it created. (FAQ above.)

What the comparison claims for this add-in, and where it is checked: free Excel on the web with a Microsoft account (Judge quick start); any OpenAI-compatible `chat/completions` endpoint, `qwen3-next-80b-instruct` in the hosted proxy's settings and the dev proxy; the model's output is OpenUI Lang parsed and evaluated by lang-core, with no `eval` or `new Function` in `src/`; the source sheet is only read, and `resetSheet` throws `NotOwnedError` for any sheet not in the registry (`src/office/registry.ts`, STATUS.md). The same language has React, Vue, Svelte and Angular renderers upstream (`@openuidev/lang-core` README).
