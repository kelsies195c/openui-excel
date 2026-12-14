/** npm run docs: writes docs/DEFAULT-LIBRARY.md from src/library/coverage.ts. */
import { writeFileSync } from "node:fs";
import { coverageMarkdown } from "../src/library/coverage";
import { reactUi } from "../src/library/openui";

writeFileSync("docs/DEFAULT-LIBRARY.md", coverageMarkdown(reactUi.spec.componentGroups ?? [], reactUi.version));
console.log("docs/DEFAULT-LIBRARY.md");
