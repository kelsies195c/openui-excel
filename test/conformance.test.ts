import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { sheetLevel1, sheetLevel2, type FixtureCase } from "../src/conformance/sheet";
import { fixturesDir, loadFixtureSpec } from "../src/library/fixture";

const root = fixturesDir();
const spec = loadFixtureSpec();
const dirs = (path: string) =>
  readdirSync(path, { withFileTypes: true })
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort();
const cases: FixtureCase[] = dirs(root).flatMap((area) =>
  dirs(join(root, area)).map((name) => {
    const folder = join(root, area, name);
    const files = Object.fromEntries(readdirSync(folder).map((file) => [file, readFileSync(join(folder, file), "utf8")]));
    return { id: `${area}/${name}`, files };
  }),
);

describe("spec conformance through the session and the sheet", () => {
  const level1 = cases.filter((item) => !item.files["validation.json"]);
  const level2 = cases.filter((item) => item.files["interactions.json"]);

  it("has the 1.0 suite: 58 program cases, 12 with interactions", () => {
    expect(level1).toHaveLength(58);
    expect(level2).toHaveLength(12);
  });

  for (const item of level1) {
    it(`L1 ${item.id}`, async () => {
      expect(await sheetLevel1(item, spec)).toEqual([]);
    });
  }
  for (const item of level2) {
    it(`L2 ${item.id}: typing into cells and clicking button cells`, async () => {
      expect(await sheetLevel2(item, spec)).toEqual([]);
    });
  }
});
