/**
 * The streaming proof. A program is streamed into a session one piece at a time, as a model sends
 * it, onto the in-memory workbook. After every piece the incremental result is compared with a
 * fresh session given the same prefix in one push (one lang-core parse, one draw on an empty
 * workbook): the ops must be the same and the two sheets must be the same, cell for cell. Along the
 * way it counts placeholders and whether each was as tall as the block that replaced it, and
 * whether a block already on the sheet ever moved.
 */
import { createHash } from "node:crypto";
import type { RendererLibrary } from "../library/renderers";
import { createFakeExcel } from "../office/fake-excel";
import type { Anchor } from "../render/ops";
import { createSession } from "../runtime/session";

export interface StreamProof {
  /** Prefixes compared. */
  prefixes: number;
  /** Prefixes whose incremental ops equal the one-shot ops. */
  equalOps: number;
  /** Prefixes whose incrementally patched sheet equals a sheet drawn fresh from the prefix. */
  equalSheets: number;
  /** Statements that were shown as a placeholder before they arrived. */
  placeholders: number;
  /** Of those, how many had a placeholder exactly as tall as the block that replaced it, in every frame. */
  placeholdersSized: number;
  /** Placeholders that stood where their block was finally drawn (same row and column). */
  placeholdersInPlace: number;
  /** Frames in which a block that was already drawn moved to another row or column. */
  shiftFrames: number;
  /** Prefixes that differed, first few, for a report. */
  differences: number[];
}

/** JSON with object keys sorted, so two equal objects written in a different order hash the same. */
const stable = (value: unknown): string =>
  JSON.stringify(value, (_, item) =>
    item && typeof item === "object" && !Array.isArray(item) ? Object.fromEntries(Object.entries(item).sort(([a], [b]) => a.localeCompare(b))) : item,
  );
const hash = (value: unknown) => createHash("sha1").update(stable(value)).digest("hex");

/** A sheet snapshot with its lists in a fixed order: the order cells were first written in is not part of the sheet. */
function sheetHash(snapshot: object): string {
  const sorted = Object.fromEntries(
    Object.entries(snapshot).map(([key, value]) => [key, Array.isArray(value) ? value.map((item) => stable(item)).sort() : value]),
  );
  return hash(sorted);
}

/** Every split point: every character, or every `step` characters, plus statement ends. */
export function splitPoints(program: string, step = 1): number[] {
  const points = new Set<number>();
  for (let at = step; at < program.length; at += step) points.add(at);
  for (let at = program.indexOf("\n"); at >= 0; at = program.indexOf("\n", at + 1)) points.add(at + 1);
  points.add(program.length);
  return [...points].filter((at) => at > 0 && at <= program.length).sort((a, b) => a - b);
}

export async function streamProof(program: string, library: RendererLibrary, step = 1): Promise<StreamProof> {
  const final = createSession(createFakeExcel(), { intervalMs: 0, library });
  await final.replay([program]);
  await final.idle();
  const finalAnchors = final.frame()?.anchors ?? {};
  await final.dispose();

  const book = createFakeExcel();
  const live = createSession(book, { intervalMs: 0, library });
  const proof: StreamProof = { prefixes: 0, equalOps: 0, equalSheets: 0, placeholders: 0, placeholdersSized: 0, placeholdersInPlace: 0, shiftFrames: 0, differences: [] };
  const sized = new Map<string, boolean>();
  const placed = new Map<string, boolean>();
  let before: Record<string, Anchor> = {};
  let at = 0;
  for (const end of splitPoints(program, step)) {
    const last = end === program.length;
    await live.push(program.slice(at, end), last);
    await live.idle();
    at = end;
    const fresh = createFakeExcel();
    const once = createSession(fresh, { intervalMs: 0, library });
    await once.push(program.slice(0, end), last);
    await once.idle();
    const mine = live.frame();
    const theirs = once.frame();
    proof.prefixes += 1;
    const sameOps = hash(mine?.ops) === hash(theirs?.ops);
    const name = live.target()?.name ?? "";
    const sameSheet = sheetHash(book.snapshot(name)) === sheetHash(fresh.snapshot(once.target()?.name ?? ""));
    if (sameOps) proof.equalOps += 1;
    if (sameSheet) proof.equalSheets += 1;
    if ((!sameOps || !sameSheet) && proof.differences.length < 5) proof.differences.push(end);
    await once.dispose();

    for (const [id, box] of Object.entries(mine?.placeholders ?? {})) {
      const real = finalAnchors[id];
      sized.set(id, (sized.get(id) ?? true) && !!real && real.rows === box.rows);
      placed.set(id, (placed.get(id) ?? true) && !!real && real.row === box.row && real.col === box.col);
    }
    const now = mine?.anchors ?? {};
    if (Object.entries(now).some(([id, box]) => before[id] && (before[id].row !== box.row || before[id].col !== box.col))) proof.shiftFrames += 1;
    before = now;
  }
  await live.dispose();
  proof.placeholders = sized.size;
  proof.placeholdersSized = [...sized.values()].filter(Boolean).length;
  proof.placeholdersInPlace = [...placed.values()].filter(Boolean).length;
  return proof;
}
