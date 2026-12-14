/**
 * Snapshot the OpenUI default component library (`openuiLibrary` from @openuidev/react-ui) so the
 * add-in can parse, prompt and draw it without React. Writes src/library/vendor/react-ui.json.
 *
 *   npm i --no-save --prefix /tmp/react-ui @openuidev/react-ui@0.20.3 react react-dom zod zustand \
 *     @openuidev/react-lang @openuidev/react-headless
 *   REACT_UI_DIR=/tmp/react-ui/node_modules node scripts/vendor-react-ui.mjs          # write
 *   REACT_UI_DIR=/tmp/react-ui/node_modules node scripts/vendor-react-ui.mjs --check  # compare only
 *
 * --check exits 1 when the committed snapshot differs from the installed package.
 */
import { createHash } from "node:crypto";
import { readFileSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";

const dir = process.env.REACT_UI_DIR;
if (!dir) {
  console.error("Set REACT_UI_DIR to a node_modules folder that holds @openuidev/react-ui.");
  process.exit(2);
}
const pkgDir = join(dir, "@openuidev/react-ui");
const pkg = JSON.parse(readFileSync(join(pkgDir, "package.json"), "utf8"));
const entry = join(pkgDir, "dist/genui-lib/index.mjs");
const lib = await import(pathToFileURL(entry).href);

const library = lib.openuiLibrary;
const promptOptions = JSON.parse(JSON.stringify(lib.openuiPromptOptions));
const snapshot = {
  package: "@openuidev/react-ui",
  version: pkg.version,
  export: "openuiLibrary",
  entrySha256: createHash("sha256").update(readFileSync(entry)).digest("hex"),
  spec: JSON.parse(JSON.stringify(library.toSpec())),
  promptOptions,
  prompt: library.prompt(lib.openuiPromptOptions),
};
const text = `${JSON.stringify(snapshot, null, 1)}\n`;
const out = resolve("src/library/vendor/react-ui.json");

if (process.argv.includes("--check")) {
  const committed = readFileSync(out, "utf8");
  if (committed !== text) {
    console.error(`src/library/vendor/react-ui.json differs from ${pkg.name} ${pkg.version}.`);
    process.exit(1);
  }
  console.log(`react-ui ${pkg.version}: ${Object.keys(snapshot.spec.components).length} components, prompt ${snapshot.prompt.length} chars, snapshot identical`);
} else {
  writeFileSync(out, text);
  console.log(`wrote ${out}: ${pkg.version}, ${Object.keys(snapshot.spec.components).length} components`);
}
