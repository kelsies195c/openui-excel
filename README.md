# OpenUI for Excel

**The sheet is the interface.** OpenUI Lang describes a user interface as data. This add-in renders it as native Excel objects: cells, merges, number formats, Excel Tables, charts, data validation, and live formulas. The task pane is a thin console. What a person uses is the worksheet.

- **Streams visibly.** A model (or a recorded demo) streams OpenUI Lang and the sheet builds up statement by statement, with grey placeholders for what has not arrived.
- **Works on your data.** Select a range on any sheet, say "make a dashboard of this", and the model builds the UI over `Query("read_range")`, `@Each`, `@Sum` and `@Filter` on a new sheet. Edit the source cells and the dashboard follows.
- **Edits, not redraws.** A follow-up such as "make the chart a column chart" returns only the changed statements. Only those objects change on the sheet.
- **Native.** A Button is a clickable cell, a Select is a dropdown, a Table is an Excel Table, and a Metric that divides two inputs is also an Excel formula, so it stays live after the add-in has drawn it.
- **Conformant.** OpenUI 1.0 conformance 59/59, renderer 55/55, stamped into the pane footer at build time.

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
5. Open the **OpenUI for Excel** task pane. Click **SaaS metrics**, **Sales**, **Budget**, **Your data**, or **Spec tour**. No API key is required. The program streams onto the sheet. **Your data** writes a sample `Data` sheet and draws the dashboard on a new `OpenUI` sheet. **Edit** applies a recorded change to Budget. A later prompt edits the program already on the sheet. **Spec tour** draws every standard component, and the footer reports the conformance numbers from the last `npm run conformance`.

The demos are `demos/saas.oui`, `demos/sales.oui`, `demos/budget.oui`, and `demos/orders.oui`. Each file is a JSON array of OpenUI chunks, replayed over about seven seconds so the sheet fills in as the program arrives.

To ask a model, type a prompt and click **Draw on the sheet**. The task pane posts to `/api/chat` on its own origin. In development that route is a Vite proxy: it adds the key from the server environment (`OPENUI_LLM_API_BASE`, `OPENUI_LLM_API_KEY`, `OPENUI_LLM_MODEL`), forces the model, caps `max_tokens`, and streams the response. The key never reaches the browser. **Custom endpoint** is optional, for a base URL and key kept in `localStorage`.

The same proxy is a Cloudflare Worker in `worker/`. It is not deployed from this repo. The key is a Worker secret. The in-memory rate limit (30 requests per IP per hour) is per isolate, not a global quota.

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
| `npm run prompt` | Regenerate `src/library/system-prompt.txt` |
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

1. The task pane feeds chunks to a streaming parser, either from a demo file or from `/api/chat` (or a custom OpenAI-compatible `chat/completions` stream). Demos replay in about seven seconds so the sheet builds up statement by statement.
2. lang-core evaluates the tree against a small store. `Query` and `Mutation` call an in-memory tool provider. `read_range(address)` reads the workbook.
3. The renderer turns the tree into a list of operations: cells, merges, borders, tables, charts, validations, buttons, and bindings. A diff against the previous list is the only thing applied.
4. `src/office/apply.ts` writes that diff in one `Excel.run` with one `sync`. Frames are throttled to 250 ms while the program streams. Charts read a range on a hidden sheet named `_openui_data`, which also records the drawn region so the next program can clear it.
5. Selecting a button cell runs its action, then the selection moves to `M1` so the same cell can be clicked again. Editing an input or a dropdown writes the value back into the store and the dependents are drawn again.
6. Where a Metric or a chart series is a pure function of those bound cells, the cell also gets an Excel formula (`+ - * /`, comparisons, `IF`, `SUM`, `AVERAGE`, `MIN`, `MAX`, `ROUND`, `ABS`, `ROUNDDOWN`, `ROUNDUP`).

If the model returns a program with parser errors, the pane sends `message` and `hint` back once and merges the patch with `mergeStatements`. It does not retry after that.

## Component mapping

| OpenUI | On the sheet |
| --- | --- |
| `Sheet` | Title row, then the children. The grid is 12 columns. |
| `Stack` | Column, or a row whose column width is fixed by the first child. |
| `Card` | Accent title band over a filled, bordered block. |
| `Text` | A cell. A heading uses a taller row. |
| `Tag` | A pill-like cell filled with the tag colour. |
| `Metric` | Grey label, large value, an optional `delta` drawn as a green or red trend line. Formats such as `$#,##0` and `0.0%`. |
| `Button` | A styled cell. The click is `worksheet.onSelectionChanged`. |
| `Form` | Groups the inputs under it. |
| `Input` | Label plus a cream cell bound to a `$variable`. |
| `Select` | A data-validation dropdown bound to a `$variable`. The cell shows the option label. |
| `SelectItem` | One dropdown entry. |
| `Table` / `Col` | An Excel Table with a header in the theme accent. Amount columns get `$#,##0` and a `SUBTOTAL` sum in the totals row, rate columns get `0.0%` and an average. |
| `Chart` | A chart of type bar, column, line, area, pie, or donut, coloured from the theme series. The source range is on `_openui_data`. |

`Input.value` and `Select.value` are the bindable props. Built-ins are the ones in the OpenUI spec (`@Each`, `@Set`, `@Sum`, and the rest of that set). Arithmetic is the operators, not extra functions.

## Your data and edits

- **Your data.** When a range is selected, the pane sends its address, headers, column types and a small sample, and the model writes `Query("read_range", { address })`. The dashboard goes on a new `OpenUI <n>` sheet. The source sheet is never written. The session listens to `onChanged` on the source sheet, debounces, re-reads the ranges the program queries and redraws through the same diff, so editing a revenue cell moves the dashboard.
- **Edits.** With a program on the sheet, a prompt is a follow-up: the model gets the program and returns only changed or new statements, `mergeStatements` merges them, and the stream view marks the changed statements. **Start over** forgets the program. **Edit** applies a recorded change to Budget without a model.
- **Actions.** `@Set`, `@Reset` and `@Run` run from cell clicks. `@OpenUrl` uses `Office.context.ui.openBrowserWindow` and falls back to `window.open`. `@ToAssistant(message)` sends the message to the model as a follow-up.

## Conformance

`npm run conformance` runs every fixture under the 1.0 suite through lang-core with the fixture library, then checks that every fixture whose expected root is non-null renders to an operation list with no unknown component and no overlapping cells.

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

- The model sometimes writes shapes the library does not have (a range helper, a group-by). The pane sends the parser's message back once, and the prompt now teaches the common idioms, but a second miss stays on the sheet with its error shown.
- Group totals need the category names written out, taken from the sample the model is shown.
- The formula transpiler covers expressions of bound cells. A `Query` result, `@Filter`, or a field read such as `shown.amount` stays a value computed by lang-core.
- Gridlines turn off, and the title row freezes, only where the Excel API supports it (1.8 and 1.2). Verified in Excel on the web; Excel on Windows and Mac were not tried.
- Demo tools are in-memory: `sales`, `metrics`, and `save_budget`, plus `read_range`.
- The per-IP rate limit in the Worker is per isolate, not global.
- This repository does not deploy anything. See `DEPLOY.md`.
