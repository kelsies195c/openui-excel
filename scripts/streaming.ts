/**
 * npm run streaming: the streaming proof over every demo and recorded model answer, split at every
 * character. Writes src/generated/streaming.json. See src/conformance/streaming.ts.
 */
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { streamProof, type StreamProof } from "../src/conformance/streaming";
import { excelRenderer, openuiRenderer } from "../src/library/renderers";
import { programText } from "../src/taskpane/stream";

const step = Number(process.argv[2] ?? 1) || 1;
const programs: { name: string; source: string; openui: boolean }[] = [];
for (const name of ["saas", "sales", "budget", "tour", "links", "openui-tour"]) {
  const source = (JSON.parse(readFileSync(`demos/${name}.oui`, "utf8")) as string[]).join("");
  programs.push({ name, source, openui: name === "openui-tour" });
}
for (const file of readdirSync("demos/recorded").sort()) {
  const record = JSON.parse(readFileSync(`demos/recorded/${file}`, "utf8"));
  programs.push({ name: `recorded/${file.replace(/\.json$/, "")}`, source: programText(record.answer, true), openui: record.components === "openui" });
}

const total: StreamProof = { prefixes: 0, equalOps: 0, equalSheets: 0, placeholders: 0, placeholdersSized: 0, placeholdersInPlace: 0, shiftFrames: 0, differences: [] };
const rows: Record<string, StreamProof> = {};
const started = Date.now();
for (const program of programs) {
  const proof = await streamProof(program.source, program.openui ? openuiRenderer : excelRenderer, step);
  rows[program.name] = proof;
  for (const key of Object.keys(total) as (keyof StreamProof)[]) if (key !== "differences") (total[key] as number) += proof[key] as number;
  console.log(
    `${program.name.padEnd(28)} ${String(proof.prefixes).padStart(6)} prefixes  ops ${proof.equalOps}  sheet ${proof.equalSheets}  ` +
      `placeholders ${proof.placeholdersSized}/${proof.placeholders} sized, ${proof.placeholdersInPlace}/${proof.placeholders} in place  shifted frames ${proof.shiftFrames}` +
      (proof.differences.length ? `  first differences at ${proof.differences.join(", ")}` : ""),
  );
}
console.log(
  `total: ${total.equalSheets}/${total.prefixes} prefixes draw the same sheet streamed and in one shot (${total.equalOps}/${total.prefixes} same ops); ` +
    `${total.placeholdersSized}/${total.placeholders} placeholders as tall as their block, ${total.placeholdersInPlace}/${total.placeholders} where it landed; ` +
    `${total.shiftFrames} frames moved a drawn block. ${((Date.now() - started) / 1000).toFixed(0)} s.`,
);
const out = resolve("src/generated/streaming.json");
mkdirSync(dirname(out), { recursive: true });
writeFileSync(out, `${JSON.stringify({ step, programs: programs.length, ...total, differences: undefined, byProgram: rows }, null, 2)}\n`);
if (total.equalSheets !== total.prefixes || total.equalOps !== total.prefixes) process.exit(1);
