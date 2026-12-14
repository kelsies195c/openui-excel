# OpenUI for Excel

**The sheet is the interface.** An Excel add-in that renders OpenUI Lang as native Excel objects (cells, Excel Tables, charts, dropdowns, checkboxes, rules and live formulas) while the model streams it.

![All 82 OpenUI default components drawn as Excel objects in the browser playground](preview/playground/openui-library.png)

**Try it:** [browser playground](https://openui-excel.pages.dev/playground) · [in real Excel](https://openui-excel.pages.dev) · [67 s video](https://youtu.be/1sF4KvXBeBc)

```bash
git clone https://github.com/kelsies195c/openui-excel && cd openui-excel && npm ci && npm run dev   # playground at http://127.0.0.1:3000/playground.html
```

| Proof | Number | Rerun |
| --- | --- | --- |
| OpenUI default library (react-ui 0.20.3), drawn natively | **82/82** components (62 full, 20 partial, [why](docs/DEFAULT-LIBRARY.md)); schemas and prompt checked identical to upstream | `npm test` |
| Spec conformance through the add-in's own session and sheet | **L1 58/58, L2 12/12** (and L1 59/59 through lang-core) | `npm run conformance` |
| Streaming: the sheet patched after every character equals a fresh draw of that prefix | **24,289 / 24,289** prefixes over 12 programs | `npm run streaming` |
| Saved .xlsx recalculated by LibreOffice equals lang-core | **18 / 18** formulas (LibreOffice 24.2, 12 workbooks) | `npm run xlsx-check` |
| Loading placeholders as tall as the block that replaced them | **92 / 165** (12 frames still moved a drawn block) | `npm run streaming` |

CI runs all five on every push (`.github/workflows/ci.yml`; streaming at every fifth character there). Everything else (setup, architecture, the component mapping, the live model's limits, the .xlsx export, limits) is in **[docs/HOW-IT-WORKS.md](docs/HOW-IT-WORKS.md)**.
