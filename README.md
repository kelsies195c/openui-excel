# OpenUI for Excel

OpenUI Lang describes a user interface as data. This add-in renders that data as native Excel objects on the worksheet: cells, merges, number formats, Excel Tables, charts, data validation, and formulas. The task pane only starts a stream. The interface a person uses is the sheet.

A generated HTML pane would lose the point of the renderer track. Buttons are cells, a Select is a dropdown, a Table is an Excel Table, and a Metric that divides two inputs is also an Excel formula, so it stays live after the add-in has drawn it.

## 1. Judge quick start

You need Excel on the web (a Microsoft account is enough) and a place that serves this add-in over HTTPS. Excel refuses a plain HTTP sideload.

1. Build the static task pane: `npm run build`. The files land in `dist/`.
2. Host `dist/` at an HTTPS origin. Two origins already named in `host.config.json`:
   - GitHub Pages: `https://openui-excel.pages.dev/`
   - `https://openui-excel.pages.dev`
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
npm run dev
```

`npm run dev` is Vite on `http://127.0.0.1:3000`. Use it to work on the task pane and to confirm the page loads. It is plain HTTP on purpose.

This repo does not install a certificate authority. `office-addin-dev-certs` would add a system CA, so it is not part of setup. For a local HTTPS sideload, terminate TLS with a certificate you already trust (a reverse proxy, or a host you control) and set `sourceLocation` in `host.config.json` or `OPENUI_SOURCE_LOCATION` to that origin before `npm run build`.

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
| `Card` | Bordered block with a title row. |
| `Text` | A cell. A heading uses a taller row. |
| `Tag` | A small colored cell. |
| `Metric` | Grey label, large value, green or red when the label is a rate. Formats such as `$#,##0` and `0.0%`. |
| `Button` | A styled cell. The click is `worksheet.onSelectionChanged`. |
| `Form` | Groups the inputs under it. |
| `Input` | Label plus a cream cell bound to a `$variable`. |
| `Select` | A data-validation dropdown bound to a `$variable`. The cell shows the option label. |
| `SelectItem` | One dropdown entry. |
| `Table` / `Col` | An Excel Table (`TableStyleMedium2`). Amount columns get `$#,##0` and a `SUBTOTAL` sum in the totals row, rate columns get `0.0%` and an average. |
| `Chart` | A chart of type bar, column, line, area, pie, or donut. The source range is on `_openui_data`. |

`Input.value` and `Select.value` are the bindable props. Built-ins are the ones in the OpenUI spec (`@Each`, `@Set`, `@Sum`, and the rest of that set). Arithmetic is the operators, not extra functions.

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

- Gridlines turn off only when ExcelApi 1.8 is available. Older hosts keep their gridlines.
- The formula transpiler covers expressions of bound cells. A `Query` result, `@Filter`, or a field read such as `shown.amount` stays a value computed by lang-core.
- The fake workbook used in tests records formulas and does not calculate them. The number on the sheet in those tests is the lang-core value.
- Demo tools are in-memory: `sales`, `metrics`, and `save_budget`, plus `read_range`.
- The add-in clears only the region it previously drew on the target sheet.
- This repository does not deploy the add-in. Hosting `dist/` is a separate step.
