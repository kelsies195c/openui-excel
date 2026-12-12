# OpenUI for Excel

**The sheet is the interface.** OpenUI Lang describes a user interface as data. This add-in renders it as native Excel objects: cells, merges, number formats, Excel Tables, charts, data validation, and live formulas. The task pane is a thin console. What a person uses is the worksheet.

- **Streams visibly.** A model (or a recorded demo) streams OpenUI Lang and the sheet builds up statement by statement, with grey placeholders for what has not arrived.
- **Works on your data.** Select a range on any sheet, say "make a dashboard of my selection", and the model builds the UI over `Query("read_range")`, `@Distinct`, `@Each`, `@Sum` and `@Filter` on a new sheet. Edit the source cells and the dashboard follows. The source sheet is never written.
- **Every prompt gets its own sheet.** A prompt draws a new `OpenUI <n>` sheet. To change a sheet instead, switch the pane to **Edit “OpenUI n”**: the model returns only the changed statements, and only those objects change on the sheet.
- **Only its own sheets.** OpenUI records the sheets it creates on a hidden sheet and refuses to clear or draw on any other.
- **Native.** A Button is a clickable cell, a Select is a dropdown, a Table is an Excel Table, and a Metric that divides two inputs is also an Excel formula, so it stays live after the add-in has drawn it.
- **Conformant.** The upstream OpenUI 1.0 fixture suite passes 59/59 through lang-core, and 55/55 of the fixtures that have a root render without an unknown component or overlapping cells (see Conformance). Both numbers are stamped into the pane footer at build time.

## Why not just Copilot?

Copilot in Excel is great at working inside your workbook: it writes formulas, builds charts and PivotTables, and carries out multi-step edits. This is a different thing: the model describes a small app, and the add-in draws it as Excel objects that stay interactive.

| | Copilot in Excel | OpenUI for Excel |
| --- | --- | --- |
| Needs | A paid Microsoft 365 plan that includes Copilot | Free Excel on the web and this add-in |
| Model | OpenAI and Anthropic models, from Microsoft's picker | Any OpenAI-compatible endpoint; open-weights `qwen3-next-80b` today |
| What you get | Edits: cells, formulas, charts, PivotTables | An app: inputs, dropdown filters, buttons with `@Set` / `@Run` / `@Reset`, tables and charts; follow-ups patch only the changed statements |
| Your data | Edits your sheets in place, with undo | Reads your selection, never writes it; draws only on sheets it created |
| How the model acts | Changes the workbook itself in edit mode, or proposes a plan first | Never runs code: it writes an OpenUI Lang program and the renderer decides what is drawn. The same program is a portable UI spec that other OpenUI renderers, such as React, draw too |

The Copilot column comes from Microsoft's own documentation, linked in `NOTES.md`.

## 1. Judge quick start

You need Excel on the web (a Microsoft account is enough) and a place that serves this add-in over HTTPS. Excel refuses a plain HTTP sideload.

1. Build the static task pane: `npm run build`. The files land in `dist/`.
2. Host `dist/` at an HTTPS origin. Two origins already named in `host.config.json`:
   - `https://openui-excel.pages.dev` (the hosted site, see `DEPLOY.md`)
   - GitHub Pages: `https://openui-excel.pages.dev/`
3. Point the manifest at that origin and rebuild it:

   ```bash
   OPENUI_SOURCE_LOCATION=https://openui-excel.pages.dev npm run build
   ```

   `manifest.xml` at the repo root is rewritten from `manifest.template.xml`. The default origin is `https://localhost:3000`.
4. In Excel on the web: **Insert → Add-ins → Upload My Add-in**, and choose `manifest.xml`.
5. Open the **OpenUI for Excel** task pane. Under **Demos (no model needed)** click **SaaS metrics**, **Sales**, **Budget**, **Your data**, **Spec tour**, or **Links & ask**. No API key is required. Each demo streams onto its own new `OpenUI <n>` sheet. **Your data** writes sample orders to a `Data` sheet (or to `Sample orders <n>` when you already have a `Data` sheet of your own) and draws the dashboard beside it. **Budget edit** applies a recorded follow-up to the Budget sheet. **Spec tour** draws every standard component plus one broken statement, and the footer reports the conformance numbers from the last `npm run conformance`. **Links & ask** has `@OpenUrl` buttons and a `@ToAssistant` button whose answer appears in the pane.

The demos are the `.oui` files in `demos/`. Each is a JSON array of OpenUI chunks, replayed so the sheet fills in as the program arrives.

To ask a model, type a prompt (or click one of the example chips) and click **Draw on the sheet**. The pane shows where the prompt goes: a new sheet, the selection it will read, or the sheet it will edit. The task pane posts to `/api/chat` on its own origin. In development that route is a Vite proxy: it adds the key from the server environment (`OPENUI_LLM_API_BASE`, `OPENUI_LLM_API_KEY`, `OPENUI_LLM_MODEL`), forces the model, caps `max_tokens`, and streams the response. The key never reaches the browser. **Custom endpoint** is optional, for a base URL and key kept in `localStorage`.

The same proxy is a Cloudflare Worker in `worker/`. It is not deployed from this repo. The key is a Worker secret. The in-memory rate limit (120 requests per IP per hour, with `Retry-After` on a 429) is per isolate, not a global quota. The dev proxy uses the same limit.

```bash
# from worker/, after filling OPENUI_LLM_API_BASE in wrangler.toml
npx wrangler secret put OPENUI_LLM_API_KEY
npx wrangler deploy
```

Do not run `wrangler login` until you are ready to deploy. CORS allows only `OPENUI_ALLOWED_ORIGIN`.

## Dev setup

```bash
npm install --no-audit --no-fund
npm run dev        # Vite on http://127.0.0.1:3000, plain HTTP
```

Excel needs HTTPS for a sideload. Serve the same Vite server over HTTPS by pointing it at a certificate you already trust (no CA is installed by this repo), and give the dev proxy the model settings in its own environment:

```bash
HTTPS_CERT=/path/cert.pem HTTPS_KEY=/path/key.pem \
OPENUI_LLM_API_BASE=https://your-openai-compatible-host/v1 \
OPENUI_LLM_API_KEY=... OPENUI_LLM_MODEL=qwen3-next-80b-instruct \
npx vite
```

The key stays in the server process. The browser only calls `/api/chat`. Without the three `OPENUI_LLM_*` variables the offline demos still work. Deploying is in `DEPLOY.md`.

| Command | What it does |
| --- | --- |
| `npm run typecheck` | `tsc --noEmit` |
| `npm test` | Vitest, including the fake workbook |
| `npm run conformance` | OpenUI fixture suite plus a renderer check |
| `npm run preview` | Replay the three demos into HTML and PNG under `preview/` |
| `npm run preview -- budget` | One demo |
| `npm run prompt` | Regenerate `src/library/system-prompt.txt` (no selection) and `system-prompt-data.txt` (with a selection) |
| `npm run build` | Stamp `manifest.xml`, then write `dist/` |

Fixtures are read from `OPENUI_FIXTURES`, then `spec/fixtures/1.0`, then `../vendor/openui/spec/fixtures/1.0`.

## Architecture

The parser, evaluator, and system prompt come from `@openuidev/lang-core` (1.3.0). This repo does not reimplement the language.

```mermaid
flowchart LR
  pane[Task pane]
  core[lang-core parse and evaluate]
  ops[Layout and op diff]
  excel[One Excel.run]
  sheet[Worksheet]
  pane --> core --> ops --> excel --> sheet
  sheet -->|edits and clicks| core
```

1. The task pane feeds chunks to a streaming parser, either from a demo file or from `/api/chat` (or a custom OpenAI-compatible `chat/completions` stream). A new sheet is created only when the first statement arrives, so a request that fails changes nothing.
2. lang-core evaluates the tree against a small store. `Query("read_range", { address })` reads the workbook; `Mutation` calls an in-memory tool. Library functions `@Pow`, `@Pmt`, `@Distinct` and `@Upper` evaluate through lang-core's function hook.
3. The renderer turns the tree into a list of operations: cells, merges, borders, tables, charts, validations, buttons, and bindings, with column widths sized to the tables. A diff against the previous list is the only thing applied.
4. `src/office/apply.ts` writes that diff in one `Excel.run`. The hidden `_openui_data` sheet holds a registry of the sheets OpenUI created (id, name, drawn rows, saved program) and one block of chart data per sheet, so redrawing one sheet never touches another's charts. If Excel refuses a frame, the session clears its own sheet and draws the whole program again, so buttons and inputs line up again.
5. Selecting a button cell runs its action, then the selection moves back to `A1` so the same cell can be clicked again. Editing an input or a dropdown writes the value back into the store and the dependents are drawn again. One session per sheet; a replaced or deleted sheet's session removes its event handlers.
6. Where a Metric or a chart series is a pure function of those bound cells, the cell also gets an Excel formula (`+ - * /`, comparisons, `IF`, `SUM`, `AVERAGE`, `MIN`, `MAX`, `ROUND`, `ABS`, `ROUNDDOWN`, `ROUNDUP`, `POWER`, `PMT`).

After a model turn the pane checks the program: parser errors, a `$name` that is never declared, a `Query` stored in a `$` variable, and a statement that uses its own name. If any is found it sends them back once and merges the patch with `mergeStatements`. It does not retry after that. Fields that are not columns of the range read are shown as a warning in the pane.

## Component mapping

| OpenUI | On the sheet |
| --- | --- |
| `Sheet` | Title row, then the children. The grid is 12 columns. |
| `Stack` | Column, or a row that splits the width between its children. In a column, buttons, inputs, metrics and charts keep a capped width, and two charts in a row sit side by side. |
| `Card` | Accent title band over a filled, bordered block, as wide as its content. |
| `Text` | A cell. A heading uses a taller row. Only text longer than its row wraps. A Mutation status reads "Not run yet", "Running…", "Done ✓" or "Failed". |
| `Tag` | A pill-like cell filled with the tag colour. |
| `Metric` | Grey label, large value, an optional `delta` drawn as a trend line. Money gets `$`, a rate gets `%` only when its label says so, and a rise in churn, cost or burn is red, not green. |
| `Button` | A styled cell. The click is `worksheet.onSelectionChanged`. |
| `Form` | Groups the inputs under it. |
| `Input` | Label plus a cream cell bound to a `$variable`. |
| `Select` | A data-validation dropdown bound to a `$variable`. The cell shows the option label. |
| `SelectItem` | One dropdown entry. |
| `Table` / `Col` | An Excel Table with a header in the theme accent. Columns read from a range keep the source number format. Columns that add up (amounts, counts) get a `SUBTOTAL` sum in a totals row written under the table; prices, rates, levels, balances and MRR get none. |
| `Chart` | A chart of type bar, column, line, area, pie, or donut, coloured from eight theme series colours. Bar charts list categories in the table's order, and value axes start at zero. The source range is the sheet's block on `_openui_data`. |

`Input.value` and `Select.value` are the bindable props. Built-ins are the ones in the OpenUI spec (`@Each`, `@Set`, `@Sum`, and the rest of that set). The library adds `@Pow(base, exp)`, `@Pmt(rate, periods, principal)`, `@Distinct(list)` and `@Upper(text)`; OpenUI Lang has no `^` operator.

Excel on the web refuses `Table.showTotals` when any merged range sits below the table, which a sheet layout nearly always has. The totals row is therefore plain cells under the table (`SUBTOTAL(109, …)`), written before the table is created so Excel does not pull it into the table.

## Your data and edits

- **Your data.** When a range of more than one cell is selected on a sheet OpenUI did not draw, the pane names it ("reads your selection Data!A1:E41") and sends the model its address, exact headers, column types, a five-row sample, every distinct value of each text column and min/max/sum of each number column. The model writes `Query("read_range", { address })` and gets only that tool; without a selection it gets no tools and writes literal data. The dashboard goes on a new `OpenUI <n>` sheet and the source sheet is never written. The session listens to `onChanged` on the source sheet, debounces, re-reads the ranges the program queries and redraws through the same diff, so editing a revenue cell moves the dashboard.
- **Edits.** Switch the pane to **Edit “OpenUI n”** (enabled on a sheet OpenUI drew): the model gets the program and returns only changed or new statements, `mergeStatements` merges them, and the stream view marks the changed statements. The program is saved beside the sheet, so a reloaded pane reconnects to it without drawing it again. **Budget edit** applies a recorded change without a model.
- **Actions.** `@Set`, `@Reset` and `@Run` run from cell clicks. `@OpenUrl` uses `Office.context.ui.openBrowserWindow` and falls back to `window.open`. `@ToAssistant(message)` asks the model; the answer appears in the pane, and the sheet changes only when the button asks for a change.
- **Errors.** A 429 says the model is busy and when to try again (from `Retry-After`), a network failure says to retry in a few seconds; both say nothing on the sheet changed.

## Conformance

`npm run conformance` runs every fixture of the upstream OpenUI 1.0 suite through lang-core with the fixture library and compares the result to the fixture's expectation. Those 59 numbers test the upstream parser and evaluator, not this add-in. The `renderer` line is this repo's own check: each of the 55 fixtures whose expected root is non-null is rendered by the Excel layout, and it passes when the operation list has no unknown component and no two operations write the same cell. It does not compare against a picture of the sheet.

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
| **total** | **59** | **0** |
| renderer | 55 | 0 |

lang-core prints `Unexpected unmapped Comp node: Query` while it evaluates a `Query` call. The fixture still passes. The renderer check covers the 55 fixtures whose expected root is non-null.

## Limits

- The model is the weak link. One repair turn catches parser errors and the slips listed above, but a program that is valid and wrong (a filter some charts ignore, a column left out) is drawn as written.
- The formula transpiler covers expressions of bound cells. A `Query` result, `@Filter`, or a field read such as `shown.amount` stays a value computed by lang-core.
- Number formats, totals and colours come from column labels and values. An unusual label can still get the wrong format.
- The manifest asks for ExcelApi 1.8 (data validation, `getRangeByIndexes`, sheet events). Verified in Excel on the web; Excel on Windows and Mac were not tried.
- The demo tools `sales`, `metrics` and `save_budget` exist only for the recorded demos; the model is never offered them.
- The per-IP rate limit is per process (Vite) or per isolate (Worker), not global.
- This repository does not deploy anything. See `DEPLOY.md`.
