# OpenUI for Excel

OpenUI Lang, drawn as native Excel objects on the worksheet: cells, merged ranges, number formats, Tables, charts, data validation, and formulas.

This file is the install map. The judge walkthrough, architecture, and conformance numbers are filled in when the renderer is complete.

## Run the checks

```bash
npm install --no-audit --no-fund
npm run typecheck
npm test
```

## Task pane dev server

`npm run dev` serves the task pane over plain HTTP on port 3000. That server is for local UI work and the HTML previews.

Excel on the web only sideloads an add-in from HTTPS. This repo does not install a certificate authority. To sideload, either:

- point `host.config.json` `sourceLocation` (or `OPENUI_SOURCE_LOCATION`) at an HTTPS host you already trust, then `npm run build`, or
- publish the `dist/` output to GitHub Pages at `https://openui-excel.pages.dev/` or to `https://openui-excel.pages.dev`.

`manifest.xml` is generated from `manifest.template.xml`. Its `SourceLocation` follows that origin and defaults to `https://localhost:3000/taskpane.html`.
