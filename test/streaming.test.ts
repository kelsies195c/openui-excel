import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { splitPoints, streamProof } from "../src/conformance/streaming";
import { excelRenderer, openuiRenderer } from "../src/library/renderers";
import { programText } from "../src/taskpane/stream";

const demo = (name: string) => (JSON.parse(readFileSync(`demos/${name}.oui`, "utf8")) as string[]).join("");
const recorded = (name: string) => programText(JSON.parse(readFileSync(`demos/recorded/${name}.json`, "utf8")).answer, true);

// npm run streaming does this at every character for every demo and recording; here a coarser split keeps the suite fast.
describe("streaming proof", () => {
  it("splits at every step and at every statement end", () => {
    expect(splitPoints("a = 1\nb = 2\n", 4)).toEqual([4, 6, 8, 12]);
  });

  for (const [name, source, library] of [
    ["budget demo", demo("budget"), excelRenderer],
    ["links demo", demo("links"), excelRenderer],
    ["recorded loan answer, default library", recorded("loan-openui"), openuiRenderer],
  ] as const) {
    it(`${name}: every prefix draws the same sheet streamed as in one shot`, async () => {
      const proof = await streamProof(source, library, 29);
      expect(proof.prefixes).toBeGreaterThan(30);
      expect(proof.equalOps).toBe(proof.prefixes);
      expect(proof.equalSheets).toBe(proof.prefixes);
      expect(proof.placeholders).toBeGreaterThan(0);
    }, 30_000);
  }
});
