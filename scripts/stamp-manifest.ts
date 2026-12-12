import { readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { sourceLocation } from "../src/host-config";

const root = process.cwd();
const template = readFileSync(resolve(root, "manifest.template.xml"), "utf8");
const source = sourceLocation();
const manifest = template.replaceAll("__SOURCE__", source);
writeFileSync(resolve(root, "manifest.xml"), manifest);
console.log(`manifest.xml SourceLocation ${source}/taskpane.html`);
