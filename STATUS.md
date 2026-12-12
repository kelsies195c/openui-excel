# Status

Local repository, not deployed (see `DEPLOY.md`). Everything below was checked in Excel on the web (ExcelApi up to 1.17 reported) through the Vite dev server, with the model behind the same-origin proxy. Screenshots of the latest round are in `preview/after/`.

## Checks

| Command | Result |
| --- | --- |
| `npm run typecheck` | passes |
| `npm test` | 9 files, 69 tests, all passing, no network |
| `npm run conformance` | upstream fixtures 59/59, renderer 55/55 (what these mean is in the README) |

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

## Look and feel

Column widths follow the table content, buttons, inputs and metrics keep a capped width, two charts sit side by side, cards and forms are as wide as their content. Money is `$`, a fraction is a percent only when its label says so, totals sum only additive columns, a rise in churn or cost is red, camelCase labels read as words, a Mutation status reads "Not run yet" / "Done ✓", eight series colours, bar charts in table order with value axes from zero, and the selection returns to A1 after a draw. The Spec tour uses a coffee roaster's week instead of placeholders. **Links & ask** shows `@OpenUrl` (checked with `openBrowserWindow` stubbed, so no window opened) and `@ToAssistant`, whose answer appears in the pane (`preview/after/links-assistant-reply.png`).

## Still weak

- Valid but wrong programs from the model (prompts 4 and 9) are drawn as written.
- Formats and totals are inferred from labels; unusual labels can still be formatted wrong.
- Excel on Windows and Mac, a hosted sideload and the Cloudflare Worker were not run.
