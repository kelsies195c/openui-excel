import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";

// Bundle a TS script with the esbuild we already have, then run it. No extra runner.
const entry = resolve(process.argv[2] ?? "");
const args = process.argv.slice(3);
const dir = mkdtempSync(join(tmpdir(), "openui-excel-"));
const outfile = join(dir, "run.mjs");
const esbuild = resolve("node_modules/esbuild/bin/esbuild");

const built = spawnSync(
  esbuild,
  [
    entry,
    "--bundle",
    "--platform=node",
    "--format=esm",
    "--packages=external",
    `--outfile=${outfile}`,
    "--log-level=warning",
  ],
  { stdio: "inherit" },
);
if (built.status !== 0) process.exit(built.status ?? 1);

const ran = spawnSync(process.execPath, [outfile, ...args], { stdio: "inherit" });
rmSync(dir, { recursive: true, force: true });
process.exit(ran.status ?? 1);
