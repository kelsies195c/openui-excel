import { readFileSync } from "node:fs";
import { inflateRawSync } from "node:zlib";
import { describe, expect, it } from "vitest";
import { chartXml, colName, crc32, exportFake, fileFormula, zip } from "../src/export/xlsx";
import { excelRenderer } from "../src/library/renderers";
import { createFakeExcel } from "../src/office/fake-excel";
import { createSession } from "../src/runtime/session";

/** The stored entries of a zip, by name, checking each CRC on the way. */
function unzip(bytes: Uint8Array): Map<string, string> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const out = new Map<string, string>();
  let at = 0;
  while (view.getUint32(at, true) === 0x04034b50) {
    const method = view.getUint16(at + 8, true);
    const crc = view.getUint32(at + 14, true);
    const size = view.getUint32(at + 18, true);
    const nameLength = view.getUint16(at + 26, true);
    const extra = view.getUint16(at + 28, true);
    const name = new TextDecoder().decode(bytes.subarray(at + 30, at + 30 + nameLength));
    const start = at + 30 + nameLength + extra;
    const raw = bytes.subarray(start, start + size);
    const data = method === 8 ? new Uint8Array(inflateRawSync(raw)) : raw;
    expect(crc32(data)).toBe(crc);
    out.set(name, new TextDecoder().decode(data));
    at = start + size;
  }
  return out;
}

describe("xlsx export", () => {
  it("writes a zip whose entries check out", () => {
    const files = unzip(zip([{ name: "a.txt", text: "hello" }, { name: "b/ü.xml", text: "<x/>" }]));
    expect([...files]).toEqual([["a.txt", "hello"], ["b/ü.xml", "<x/>"]]);
    expect(crc32(new TextEncoder().encode("The quick brown fox jumps over the lazy dog"))).toBe(0x414fa339);
  });

  it("names columns and prefixes functions newer than Excel 2007", () => {
    expect([colName(0), colName(25), colName(26), colName(701)]).toEqual(["A", "Z", "AA", "ZZ"]);
    expect(fileFormula('=IMAGE("x.png","a",1)')).toBe('_xlfn.IMAGE("x.png","a",1)');
    expect(fileFormula("=SUM(A1:A3)")).toBe("SUM(A1:A3)");
  });

  it("saves a drawn sheet with its table, chart, merges, validation and formulas", async () => {
    const book = createFakeExcel();
    const session = createSession(book, { intervalMs: 0, library: excelRenderer });
    await session.replay([(JSON.parse(readFileSync("demos/saas.oui", "utf8")) as string[]).join("")]);
    await session.idle();
    const files = unzip(exportFake(book));
    expect(files.has("[Content_Types].xml")).toBe(true);
    const workbook = files.get("xl/workbook.xml")!;
    expect(workbook).toContain('name="OpenUI 1"');
    expect(workbook).toContain('state="hidden"');
    expect(workbook).toContain('fullCalcOnLoad="1"');
    const sheetFile = [...files.keys()].find((name) => /worksheets\/sheet\d+\.xml$/.test(name) && files.get(name)!.includes("tablePart"))!;
    const sheet = files.get(sheetFile)!;
    expect(sheet).toContain("<mergeCell ");
    expect(sheet).toContain('<dataValidation type="list"');
    expect([...files.keys()].some((name) => /^xl\/tables\/table\d+\.xml$/.test(name))).toBe(true);
    expect([...files.keys()].some((name) => /^xl\/charts\/chart\d+\.xml$/.test(name))).toBe(true);
  });

  it("keeps formulas with lang-core's value as the cached result", async () => {
    const book = createFakeExcel();
    const session = createSession(book, { intervalMs: 0, library: excelRenderer });
    await session.replay([(JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[]).join("")]);
    await session.idle();
    const sheets = [...unzip(exportFake(book)).values()].join("");
    expect(sheets).toMatch(/<f>[^<]+<\/f><v>[^<]+<\/v>/);
    expect([...unzip(exportFake(book, { cached: false })).values()].join("")).not.toMatch(/<\/f><v>/);
  });

  it("writes stacked bars and gaps in a chart", () => {
    const xml = chartXml({ id: "c", type: "BarStacked", title: "T", row: 0, col: 0, rows: 5, cols: 5, labels: ["a", "b"], series: [{ name: "s", values: [1, Number.NaN] }] });
    expect(xml).toContain('<c:barDir val="bar"/><c:grouping val="stacked"/>');
    expect(xml).toContain('<c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit>');
  });
});
