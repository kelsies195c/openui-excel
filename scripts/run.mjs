import { spawnSync } from "node:child_process";
import { mkdirSync, rmSync } from "node:fs";
import { join, resolve } from "node:path";

// Bundle a TS script with the esbuild we already have, then run it. The bundle
// stays inside the repo so Node can resolve node_modules. No extra runner.
const entry = resolve(process.argv[2] ?? "");
const args = process.argv.slice(3);
const dir = resolve(".cache");
mkdirSync(dir, { recursive: true });
const outfile = join(dir, "run.mjs");
const esbuild = resolve("node_modules/esbuild/bin/esbuild");
const root = resolve(".");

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
  { stdio: "inherit", cwd: root },
);
if (built.status !== 0) process.exit(built.status ?? 1);

const ran = spawnSync(process.execPath, [outfile, ...args], { stdio: "inherit" });
rmSync(dir, { recursive: true, force: true });
process.exit(ran.status ?? 1);
