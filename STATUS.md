# Status

The hosted copy is `https://openui-excel.pages.dev` (see `DEPLOY.md`), with the browser playground at `/playground`. Most of what follows was checked in Excel on the web (ExcelApi up to 1.17 reported) through the Vite dev server, with the model behind the same-origin proxy; the hosted sideload is its own section below. Screenshots of the latest round are in `preview/after/`.

## Checks

| Command | Result |
| --- | --- |
| `npm run typecheck` | passes |
| `npm test` | 188 tests, all passing, no network (89 before round 2) |
| `npm run conformance` | lang-core 59/59, renderer layout 55/55, L1 through the sheet 58/58, L2 through the sheet 12/12 |
| `npm run streaming` (every character) | 24,289 / 24,289 prefixes equal a fresh draw (ops and sheet), 12 programs; placeholders 92/165 final height, 55/165 final position; 12 frames moved a drawn block |
| `npm run xlsx-check` | 18 / 18 formula results equal lang-core after LibreOffice 24.2 recalculation, 12 workbooks; 2 `IMAGE()` cells not compared |
| `npm run build` | passes |

Round 2 (branch `renderer-v2`, 2026-12-14): the 82 OpenUI default components drawn as Excel objects, conformance through the sheet, the streaming proof, Download .xlsx, the live model off by default with caps, CI. Decisions and what was not verified in real Excel: NOTES.md, "Round 2". Playground screenshots of this round, taken headless from the built `dist/`: `preview/playground/openui-library.png` (the default-library demo), `r2-openui-inputs.png` (checkboxes, radios, buttons), `r2-live-off.png` (live model off, recorded answer offered), `r2-recorded-loan.png` (a recorded default-library answer with the model's own errors shown).

## Browser playground (checked in headless Chromium)

`/playground` runs the add-in's pane and session on the in-memory workbook (`src/office/fake-excel.ts`) and draws it as a sheet. Checked through the Vite dev server (live model behind the same-origin proxy) at 1440×900, 1920×1080 and 820 px wide, and the built `dist/` through `vite preview`. Screenshots `preview/playground/01` to `22`.

| Item | How it was checked |
| --- | --- |
| Every demo | SaaS, Sales, Budget, Budget edit, Your data, Spec tour and Links & ask each drew its own `OpenUI <n>` tab in about 7 s, statement by statement, with the program streaming in the Program tab. Spec tour reports its one broken statement, as in Excel. |
| Live prompt | "A loan calculator with amount, rate and years" drew in 2.3 s: $250,000, 6.5 %, 30 years, monthly payment `=PMT(((E4/100)/12),(I4*12),-(A4))` = $1,580.17, total interest $318,861, total paid $568,861, area chart of the balance (`17-loan-live.png`). |
| Input edit | Typing 15 over Years and Enter: the payment cell kept its formula and read $2,177.77, interest $141,998, the chart redrew (`18-loan-years-15.png`). Budget: Spend 42000 → 50000 gave runway `=(I4/E4)` = 10.08, shown 10.1 (`08`). |
| Dropdown | Sales: **West** from the arrow's list left 2 rows, total `=SUBTOTAL(109,C20:C21)` = $73,000, the column chart Ada and Ben, the donut West only (`05`, `06`). |
| Buttons | Budget **Reset inputs** put 60000 back to 42000; Budget edit's **Add one** took headcount to 9 and **Save** showed "Done ✓"; each click returned the selection to A1. |
| Your data | A drag over `Data!A1:E41` (with autoscroll) showed Average 220.19, Count 205, Sum 17,615 in the status bar, and the pane said "reads your selection Data!A1:E41". "Dashboard of this" drew `OpenUI 2` from the live model: revenue $17,455, units 160, 40 orders. Typing 1240 over `Data!E2` (240) moved its revenue to $18,455 (`14`, `15`, `16`). |
| Follow-up edit | **Edit “OpenUI 1”** with "Add a pie chart that splits the total paid into principal and interest" returned only `root` and `pieChart`; the merged program was drawn through the op diff, so only the ops that differ were written (`19`). |
| Layout | 1280 to 1920 px: grid left, pane right. At 900 px and below the pane stacks under the grid (`20`, `21`). |

Two fixes came out of this. The in-memory workbook did not evaluate formulas other than `SUBTOTAL`, so a chart whose series were Excel formulas (the Budget cash line) read zeros there; it now evaluates every formula the add-in writes and recalculates after each write, and charts read their source range live, as Excel's do. And the pane did not name a selection on the sample `Data` sheet, because that sheet is in the registry; it now treats a data sheet like the person's own, as `describeSelection` already did.

## Hosted sideload (verified in Excel on the web)

| Item | How it was checked |
| --- | --- |
| Sideload from the hosted origin | `https://openui-excel.pages.dev/manifest.xml` was downloaded and uploaded with **Add-ins → More Add-ins → My Add-ins → Upload My Add-in**. The pane loaded from `https://openui-excel.pages.dev/taskpane`: Pages answers `/taskpane.html` with a 308 to `/taskpane`, and Office followed it and initialised (`Office.context.host` = `Excel`). |
| Offline demo | **SaaS metrics** drew `OpenUI 2` in 10.1 s with no errors: MRR 84,200, ARR 1,010,400, net retention 1.18, churn 0.024, the six-month table and the MRR line chart (`preview/after/hosted-saas.png`). |
| Live prompt through the Pages proxy | "A loan calculator with amount, rate and years" drew `OpenUI 3` in 6.4 s through `/api/chat` on the same origin, no repair turn. Read back: 250000, 6.5 %, 30 years; monthly payment `=PMT(((E4/100)/12),(I4*12),-(A4))` = 1,580.17, total interest 318,861.22, total paid 568,861.22, an area chart of the balance by year (`preview/after/hosted-loan.png`). |

## Correctness and safety (verified in Excel on the web)

| Item | How it was checked |
| --- | --- |
| Draws only on sheets it created | Every demo and prompt made a new `OpenUI <n>` sheet. `resetSheet` throws `NotOwnedError` for any sheet not in the registry (test). The user's `Data` sheet was read, never written. |
| Each sheet has its own chart data | After eleven more sheets were drawn, `OpenUI 1`'s pie still read back 1200, 600, 150, 300, 200, 100, 250 and `OpenUI 7`'s three charts their own values (also a test). |
| One session per sheet | `window.openuiSessions()` showed 2 handlers for the live sheet; deleting the sheet dropped it to `[]`. Replacing a session removes its handlers (test). |
| New sheet vs edit | Follow-ups ran with **Edit “OpenUI 7”** on that sheet; the next unrelated prompt drew `OpenUI 8` and left `OpenUI 7` as it was. |
| Excel refusals | Excel refuses `Table.showTotals` when any merged range sits below the table. Reproduced on a scratch sheet, then fixed by writing the totals row as cells. The Spec tour **Apply** click, which moves the table up, now reads back `'OpenUI 2'!A30:B34` with `Total` / `=SUBTOTAL(109,B31:B34)` = 120000 under it. After any refusal the session redraws from scratch (test). |
| Failed request | With an unreachable endpoint the sheet list was unchanged and the pane said "Could not reach the model. Check the connection and try again in a few seconds. Nothing on the sheet changed." 429 handling is covered by tests. |
| Reload | After a pane reload the active sheet reconnects from its saved program without being drawn again, keeping typed input values. |

## The 12 audit prompts (after the fixes)

Live, paced, each read back with `Excel.run`. Screenshots `preview/after/prompt-<n>.png`.

| # | Prompt | Result | Read back |
| --- | --- | --- | --- |
| 1 | Personal budget | correct | Income 5000, 7 categories, Total 2800, Remaining 2200, pie chart |
| 2 | Sales pipeline | correct | 10 deals, Total 1,355,000, stage filter, column chart by stage |
| 3 | Inventory | correct | Stock value 462.70 = sum of rows, 1 item to reorder (Oat Milk 6 < 10), no sum of unit cost |
| 4 | Project tracker | partly | Counts by status 7/1/3/3 and chart correct; the table left out the Status column |
| 5 | Loan calculator | correct | 250000, 6.5%, 30 years: payment 1,580.17, total 568,861, interest 318,861 |
| 6 | Laptop comparison | correct | 4 laptops, 6 attributes, price chart, a verdict each; no totals row |
| 7 | Dashboard of `Data!A1:E41` | correct | Revenue 17,455 and units 160 match the source; all four products listed |
| 8 | Follow-up: donut + top 5 | correct | Donut West 4715, East 4485, North 4080, South 4175; top 5 1320, 1320, 1100, 880, 720, all match the source |
| 9 | Follow-up: Product filter with Shelf, rename | partly | Title "Store sales" and the Product filter with Shelf; the region charts and top 5 ignore the filters |
| 10 | Unrelated prompt (workout log) | correct | New sheet `OpenUI 8`; the edited dashboard untouched |
| 11 | Chess board | correct | Ranks in rows, files in columns, pieces in the starting position (letters) |
| 12 | Reading tracker with buttons | correct | **Log 50 pages** took Pages read 120 to 170 and Progress to 44.3%, Pages left 579; **Start over** back to 120 |

10 of 12 fully correct, 2 partly. The first round found three more failures that are now caught before drawing: `$remaining` used for a computed value (blank metric), `$data = Query(...)` (dashboard of zeros), and `shown = ... shown ...` (circular filter).

## Inline controls and chart type changes (fixed, verified in Excel on the web)

| Item | How it was checked |
| --- | --- |
| A `Select` or `Input` written inline, as in `filters = Stack([Select(...), Select(...)], "row")`, did nothing | Cause: a binding was only made for a node with its own statement name. Every element now gets an identity, its statement name or its parent statement plus the path to it (`filters.children.0`), so inline controls, buttons, tables and charts are bound and keyed the same way across redraws and patches. Live: "Dashboard of this with a region filter and a product filter" on `Data!A1:E41`, then an edit that put both dropdowns inline in one row. Picking **West** from the inline dropdown read back Total Revenue 4715, Units 40, Avg 471.50, Orders 10; adding **Desk** gave 1080, 9, 360, 3; both charts followed. All equal the sums of the matching `Data` rows. Screenshots `preview/after/inline-select-*.png`. |
| Changing a chart from donut back to bar redrew the sheet from scratch | Cause: Excel on the web refuses `ChartAxis.minimum` on a bar chart that was a pie or donut, even after the type change has synced, once its category axis has had `tickLabelPosition` set. A round chart that gets axes now goes through a column chart first, axes are set in a later sync and only for types that have them, and a refused axis is cosmetic, like colours. Live edits: region chart bar → donut → bar, product chart bar → pie → line → area → bar. Each read back the new type (`BarClustered` with value axis minimum 0 at the end) with the same Excel chart and table ids, so nothing was redrawn. Screenshots `preview/after/chart-donut.png`, `chart-bar-again.png`. |

A model can still write a valid program whose table ignores the filter. In this run the dashboard's own table, a nested `@Each`, paired regions with products row by row. That is the model's program, not the binding.

## Look and feel

Column widths follow the table content, buttons, inputs and metrics keep a capped width, two charts sit side by side, cards and forms are as wide as their content. Money is `$`, a fraction is a percent only when its label says so, totals sum only additive columns, a rise in churn or cost is red, camelCase labels read as words, a Mutation status reads "Not run yet" / "Done ✓", eight series colours, bar charts in table order with value axes from zero, and the selection returns to A1 after a draw. The Spec tour uses a coffee roaster's week instead of placeholders. **Links & ask** shows `@OpenUrl` (checked with `openBrowserWindow` stubbed, so no window opened) and `@ToAssistant`, whose answer appears in the pane (`preview/after/links-assistant-reply.png`).

## Still weak

- Valid but wrong programs from the model (prompts 4 and 9) are drawn as written.
- Formats and totals are inferred from labels; unusual labels can still be formatted wrong.
- Excel on Windows and Mac were not run.
