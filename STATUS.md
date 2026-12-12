# Status

All six phases of TASK2 are in the tree and were checked in Excel on the web (screenshots in `preview/excel/`). Nothing is deployed. See `DEPLOY.md`.

## Phases (all verified in real Excel on the web)

| Phase | What works | Real-Excel check |
| --- | --- | --- |
| A. Live model | `/api/chat` proxy in Vite and in `worker/`, pane default, custom endpoint kept, one self-heal retry on any parser error, statement-by-statement replay (7-8 s per demo) | 3 live prompts, below |
| B. Your data | Selected range goes to the model as address, headers, types, sample; `read_range` dashboard on `OpenUI <n>`; `onChanged` keeps it live; demo "Your data" | Edited `Data!E2` 240 to 100000: Revenue metric read back 17455, then 117215 |
| C. Edits and actions | Follow-up returns changed statements only, `mergeStatements`, changed statements marked in the stream view, Edit demo, Start over, `@OpenUrl`, `@ToAssistant`, `@Set`, `@Reset`, `@Run` | Edit demo: chart became `BarClustered`. Model follow-up "column chart + annual payroll" changed 4 statements in 1.4 s: chart read back `ColumnClustered`, Annual Payroll 960000. `openBrowserWindow` called with the URL (stubbed, no window opened). A `@ToAssistant` cell click started a model turn |
| D. Spec tour | Every standard component, a Query, a Mutation, one broken statement; footer from `npm run conformance` | Broken `Widget` shows in the status, the rest renders. Footer reads "OpenUI 1.0 conformance 59/59 · renderer 55/55" |
| E. Look and feel | Card title band and fill, table header in the accent, Metric `delta` trend, pill tags, theme series colours (per slice for pie and donut), frozen title row, category labels kept low, redesigned pane | `preview/excel/*.png`, every demo compared |
| F. Docs | README, DEPLOY.md, NOTES.md, this file | Production build and the Worker bundle build |

## Live prompts (qwen3-next-80b through the proxy, in Excel on the web)

| Prompt | Time to done | Result |
| --- | --- | --- |
| Runway planner: headcount, salary, cash inputs, burn and runway metrics, 12 month line chart | 10.9 s, 6 frames | Drew inputs, metrics (burn 80000, runway 1.5) and the chart |
| Runway planner with cash, burn and revenue, 24 month line chart | 13.5 s, 6 frames (the first two tries wrote `@Range` and a list comprehension and the heal turn did not fix them; a prompt example did) | 24 point line, burn 2000, runway 50 |
| With `Data!A1:E41` selected: "dashboard of this: total revenue, total units, revenue by product" | 6.0 s, 5 frames | Revenue $17,455, units 160, column chart by product, via `read_range` and `@Each`. The model listed only two of the four products (it saw a short sample) |
| Follow-ups on the first sheet | 1.4 s and 1.1 s | Column chart plus a payroll metric, then two buttons |

Screenshots: `preview/excel/saas.png`, `sales.png`, `budget.png`, `your-data.png`, `tour-forms.png`, `tour-charts.png`, `tour-charts2.png` (all six chart types read back as Bar, Column, Line, Area, Pie, Doughnut), `edit.png`, `live-runway.png`, `live-your-data.png`.

## Bugs found and fixed while verifying

- Card fill painted over its own title band and over table headers written in an earlier frame. The fill now goes under the children and the header is styled after each fill.
- Chart formulas used an unquoted sheet name. For `OpenUI 6` Excel read it as an external link and showed "Trust workbook links". Names are quoted now.
- A chart whose series differ from the program made the colour pass throw. That pass is cosmetic and no longer fails the frame.
- Self-heal ignored errors that had a message but no hint.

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

`npm test` — 7 files, 32 tests, all passing. `npm run typecheck` passes. `npm run build` writes `dist/`.

## Preview PNGs (offline renderer)

- `preview/saas.png`
- `preview/sales.png`
- `preview/budget.png`

The matching HTML grids are `preview/saas.html`, `preview/sales.html`, and `preview/budget.html`.

## Verified in Excel on the web

| Demo | Time to done | Checked by hand |
| --- | --- | --- |
| SaaS metrics | 3.1 s (was 40 s+, never finished) | KPIs, `$`/`%` table with sum and average totals, line chart, period dropdown refetches metrics |
| Sales | 2.0 s | Column and doughnut charts, dropdown filter redraws charts and table |
| Budget | 2.7 s | Input edits recalculate Excel formulas and the chart, Reset button runs from a cell click |

Gridlines off and a clean switch between demos were checked too.

## Still needs checking

A refused frame in real Excel (tested only with a fake host), Excel desktop, a hosted sideload, live model streaming, and bar, area, and pie charts. Details are in NOTES.md.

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
