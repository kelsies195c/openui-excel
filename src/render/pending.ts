import {
  createParser,
  defineComponent,
  type Library,
  type LibraryJSONSchema,
  type ParseResult,
} from "@openuidev/lang-core";
import * as z from "zod/v4";
import type { LibraryKind } from "./layout";

/**
 * While an answer streams, a statement can name children that have not arrived yet. lang-core drops
 * such references from the tree, so the sheet would close the gap and then open it again when the
 * child arrives. To keep the slot, the render parse defines every unresolved name as
 * `name = OpenUIPending("name")`, and the layout draws that as a grey block sized to what the name
 * most likely is. Only drawing uses this parse; state, queries and errors use lang-core's own result.
 */
export const PENDING = "OpenUIPending";

/** Rows a pending reference reserves, from its name: a chart is a chart-sized block, a KPI three rows. */
export function pendingHeight(name: string, library: LibraryKind): number {
  const key = name.replace(/([a-z])([A-Z])/g, "$1 $2").toLowerCase();
  const chartRows = library === "openui" ? 14 : 12;
  if (/chart|graph|plot|trend|pie|donut|bars?\b|line\b|area\b|radar|scatter|share/.test(key)) return chartRows;
  if (/table|grid|rows\b|list|ledger|log\b|schedule|history|board/.test(key)) return 6;
  if (/kpi|metric|stat|total|count|sum\b|avg|average|summary|revenue|mrr|arr\b|churn|runway|payment/.test(key)) return 3;
  if (/input|field|filter|select|picker|dropdown|search|amount|rate\b|years?\b|period|region/.test(key)) return 2;
  if (/title|header|heading|hero/.test(key)) return 2;
  if (/button|action|cta|save|submit|reset|send|log\b|bump|add\b|ask/.test(key)) return 1;
  return 1;
}

const pendingSchemaCache = new WeakMap<object, LibraryJSONSchema>();

/** The library's JSON schema plus the OpenUIPending component. */
export function pendingSchema(schema: LibraryJSONSchema): LibraryJSONSchema {
  const cached = pendingSchemaCache.get(schema);
  if (cached) return cached;
  const { $defs: defs = {}, properties } = schema as { $defs?: Record<string, unknown>; properties?: Record<string, unknown> };
  const next = {
    ...schema,
    // lang-core takes the component list from `properties` when a schema has it, else from `$defs`.
    ...(properties ? { properties: { ...properties, [PENDING]: { $ref: `#/$defs/${PENDING}` } } } : {}),
    $defs: {
      ...defs,
      [PENDING]: { type: "object", properties: { name: { type: "string" } }, required: ["name"] },
    },
  } as LibraryJSONSchema;
  pendingSchemaCache.set(schema, next);
  return next;
}

const pendingLibraryCache = new WeakMap<object, Library>();

/** The library plus OpenUIPending, for evaluating a render parse. */
export function pendingLibrary(library: Library): Library {
  const cached = pendingLibraryCache.get(library);
  if (cached) return cached;
  const extra = defineComponent({ name: PENDING, description: "", props: z.object({ name: z.any() }), component: null });
  const next = {
    ...library,
    components: { ...library.components, [PENDING]: extra },
    toJSONSchema: () => pendingSchema(library.toJSONSchema()),
  } as Library;
  pendingLibraryCache.set(library, next);
  return next;
}

/**
 * Names lang-core reported unresolved that stand as an element of a list, as children do in
 * `Stack([header, kpis, chart])`. A name used in an expression (`data.rows`, `total * 2`) is a
 * value, not a slot, and stays unresolved.
 */
export function pendingNames(result: ParseResult, source: string): string[] {
  return (result.meta.unresolved ?? []).filter(
    (name) => /^[A-Za-z_]\w*$/.test(name) && name !== "root" && new RegExp(`[[,]\\s*${name}\\s*(?=[,\\]])`).test(source),
  );
}

/**
 * A parse of `source` in which every pending name stands for a placeholder. The stubs go first: the
 * entry is still `root` (or the first call of the root component), and a later real definition of
 * the same name, even a partial one, wins.
 */
export function parseWithPending(source: string, names: string[], schema: LibraryJSONSchema, root: string | undefined): ParseResult {
  const stubs = names.map((name) => `${name} = ${PENDING}(${JSON.stringify(name)})\n`).join("");
  return createParser(pendingSchema(schema), root).parse(stubs + source);
}
