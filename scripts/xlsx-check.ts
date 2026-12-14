/**
 * npm run xlsx-check: draws every demo and recorded answer, saves each workbook as .xlsx with the
 * formula results left out, has LibreOffice (headless) open and calculate it, and compares every
 * formula's result with the value lang-core computed for that cell. Writes src/generated/xlsx.json.
 *
 * Needs `soffice` on PATH. Without it, only checks that every file is a well-formed package and
 * that every formula parses as a spreadsheet formula would (balanced quotes and brackets).
 */
import { spawnSync } from "node:child_process";
import { mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { exportFake } from "../src/export/xlsx";
import { excelRenderer, openuiRenderer } from "../src/library/renderers";
import { createFakeExcel } from "../src/office/fake-excel";
import { createSession } from "../src/runtime/session";
import { programText } from "../src/taskpane/stream";

const work = join(tmpdir(), "openui-excel-xlsx-check");
rmSync(work, { recursive: true, force: true });
mkdirSync(work, { recursive: true });

const programs: { name: string; source: string; openui: boolean }[] = [];
for (const name of ["saas", "sales", "budget", "tour", "links", "openui-tour"]) {
  programs.push({ name, source: (JSON.parse(readFileSync(`demos/${name}.oui`, "utf8")) as string[]).join(""), openui: name === "openui-tour" });
}
for (const file of readdirSync("demos/recorded").sort()) {
  const record = JSON.parse(readFileSync(`demos/recorded/${file}`, "utf8"));
  programs.push({ name: `recorded-${file.replace(/\.json$/, "")}`, source: programText(record.answer, true), openui: record.components === "openui" });
}

const office = spawnSync("soffice", ["--version"], { encoding: "utf8" });
const hasOffice = office.status === 0;

/** RFC 4180 rows. */
function parseCsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') {
        field += '"';
        i += 1;
      } else if (ch === '"') quoted = false;
      else field += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === ",") {
      row.push(field);
      field = "";
    } else if (ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else if (ch !== "\r") field += ch;
  }
  if (field || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function same(expected: unknown, got: string): boolean {
  if (typeof expected === "number") {
    const value = Number(got);
    return Number.isFinite(value) && Math.abs(value - expected) <= 1e-9 * Math.max(1, Math.abs(expected));
  }
  if (typeof expected === "boolean") return got.toUpperCase() === (expected ? "TRUE" : "FALSE");
  return got === String(expected ?? "");
}

const totals = { workbooks: 0, formulas: 0, matched: 0, image: 0, mismatches: [] as string[] };
for (const program of programs) {
  const book = createFakeExcel();
  const session = createSession(book, { intervalMs: 0, library: program.openui ? openuiRenderer : excelRenderer });
  await session.replay([program.source]);
  await session.idle();
  await session.dispose();
  const file = join(work, `${program.name}.xlsx`);
  writeFileSync(file, exportFake(book, { cached: false }));
  writeFileSync(join(work, `${program.name}-cached.xlsx`), exportFake(book));
  totals.workbooks += 1;
  // Every sheet: the drawn one, and the hidden one whose formulas feed the charts.
  const formulas = book.sheetList().flatMap((tab) => book.snapshot(tab.name).cells.filter((cell) => cell.formula).map((cell) => ({ sheet: tab.name, cell })));
  const images = formulas.filter(({ cell }) => /^=?IMAGE\(/i.test(cell.formula ?? ""));
  const checked = formulas.filter((item) => !images.includes(item));
  totals.image += images.length;
  if (!hasOffice) {
    for (const { cell } of checked) {
      totals.formulas += 1;
      const text = cell.formula ?? "";
      const balanced = (text.match(/"/g) ?? []).length % 2 === 0 && [...text.replace(/"[^"]*"/g, "")].reduce((depth, ch) => (depth < 0 ? depth : depth + (ch === "(" ? 1 : ch === ")" ? -1 : 0)), 0) === 0;
      if (balanced) totals.matched += 1;
      else totals.mismatches.push(`${program.name} ${cell.formula}`);
    }
    continue;
  }
  const out = join(work, program.name);
  mkdirSync(out, { recursive: true });
  // Every sheet to its own CSV (<file>-<sheet>.csv), raw values (not as shown), UTF-8.
  const run = spawnSync(
    "soffice",
    [`-env:UserInstallation=file://${join(work, "profile")}`, "--headless", "--norestore", "--convert-to", "csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1", "--outdir", out, file],
    { encoding: "utf8", timeout: 120_000 },
  );
  if (run.status !== 0) {
    totals.mismatches.push(`${program.name}: soffice exited ${run.status}`);
    continue;
  }
  const grids = new Map<string, string[][]>();
  const gridOf = (name: string) => {
    if (!grids.has(name)) {
      const csv = readdirSync(out).find((entry) => entry === `${program.name}-${name}.csv`);
      grids.set(name, csv ? parseCsv(readFileSync(join(out, csv), "utf8")) : []);
    }
    return grids.get(name)!;
  };
  for (const { sheet: tab, cell } of checked) {
    totals.formulas += 1;
    const got = gridOf(tab)[cell.row]?.[cell.col] ?? "";
    if (same(cell.value, got)) totals.matched += 1;
    else if (totals.mismatches.length < 20) totals.mismatches.push(`${program.name} ${tab}!${cell.formula}: lang-core ${JSON.stringify(cell.value)}, LibreOffice ${JSON.stringify(got)}`);
  }
  console.log(`${program.name.padEnd(28)} ${checked.length} formulas, ${images.length} IMAGE()`);
}

const engine = hasOffice ? office.stdout.trim().split(" ").slice(0, 2).join(" ") : "none (formula sanity check only)";
console.log(`engine: ${engine}`);
console.log(`${totals.matched}/${totals.formulas} formula results equal lang-core's value across ${totals.workbooks} workbooks (${totals.image} IMAGE() cells not compared: LibreOffice has no IMAGE).`);
for (const line of totals.mismatches) console.log(`  ${line}`);
writeFileSync(resolve("src/generated/xlsx.json"), `${JSON.stringify({ engine, workbooks: totals.workbooks, formulas: totals.formulas, matched: totals.matched, imageCells: totals.image }, null, 2)}\n`);
console.log(`files in ${work}`);
if (totals.matched !== totals.formulas) process.exit(1);
