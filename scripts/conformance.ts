/**
 * OpenUI 1.0 conformance. Comparison rules: spec/fixtures/1.0/README.md.
 * Prints pass/fail per area. Exits 1 when a case fails.
 */
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { join } from "node:path";
import { isDeepStrictEqual } from "node:util";
import {
  createParser,
  createStore,
  createStreamingParser,
  evaluate,
  evaluateRoot,
  jsonToOpenUI,
  mergeStatements,
  parseStructuredRules,
  validate,
  type ElementNode,
  type EvaluationContext,
  type OpenUIError,
  type ParseResult,
} from "@openuidev/lang-core";
import { createFixtureLibrary, fixturesDir, loadFixtureSpec } from "../src/library/fixture";
import { cellConflicts } from "../src/render/ops";
import { renderTree } from "../src/render/layout";
import { sheetLevel1, sheetLevel2 } from "../src/conformance/sheet";

type Dict = Record<string, unknown>;

const spec = loadFixtureSpec();
const schema = spec.schema;
const library = createFixtureLibrary(spec);
const rootDir = fixturesDir();

const FUNCTIONS = {
  Upper: { ...spec.schema.functions?.Upper, fn: ({ text }: Dict) => String(text ?? "").toUpperCase() },
};
const actionParams = Object.fromEntries(
  Object.entries(schema.actions ?? {}).map(([name, action]) => [
    name,
    Object.keys((action as { params: { properties?: Dict } }).params.properties ?? {}),
  ]),
);

const json = <T>(value: T): T => (value === undefined ? value : JSON.parse(JSON.stringify(value)));
const same = (a: unknown, b: unknown) => isDeepStrictEqual(json(a), json(b));

type Ev = (ast: unknown) => unknown;

function summarizeAction(step: Dict, ev: Ev): Dict {
  switch (step.type) {
    case "continue_conversation":
      return {
        action: "ToAssistant",
        args: step.context == null ? [step.message] : [step.message, step.context],
      };
    case "open_url":
      return { action: "OpenUrl", args: [step.url] };
    case "set":
      return { action: "Set", args: [step.target, ev(step.valueAST) ?? null] };
    case "reset":
      return { action: "Reset", args: step.targets };
    case "run":
      return { action: "Run", args: [step.statementId] };
    default: {
      const params = (step.params as Dict) ?? {};
      const keys = actionParams[step.name as string] ?? Object.keys(params);
      return { action: step.name, args: keys.map((key) => summarize(params[key], ev)) };
    }
  }
}

function summarize(value: unknown, ev: Ev): unknown {
  if (value == null || typeof value !== "object") return value ?? null;
  if (Array.isArray(value)) return value.map((item) => summarize(item, ev));
  const node = value as Dict;
  if (node.type === "element") {
    const props = Object.entries(node.props as Dict)
      .map(([key, prop]) => [key, summarize(prop, ev)] as const)
      .filter(([, summarized]) => summarized !== null);
    return { type: node.typeName, props: Object.fromEntries(props) };
  }
  if (Array.isArray(node.steps)) {
    return { actions: (node.steps as Dict[]).map((step) => summarizeAction(step, ev)) };
  }
  if (node.__reactive === "assign") return { $binding: node.target };
  return Object.fromEntries(Object.entries(node).map(([key, prop]) => [key, summarize(prop, ev)]));
}

function evaluateResult(result: ParseResult) {
  const store = createStore();
  store.initialize(result.stateDeclarations ?? {}, {});
  const ctx: EvaluationContext = {
    getState: (name) => store.get(name) ?? null,
    resolveRef: (name) => {
      const query = result.queryStatements.find((item) => item.statementId === name);
      if (query) return query.defaultsAST ? evaluate(query.defaultsAST, ctx) : null;
      const mutation = result.mutationStatements.some((item) => item.statementId === name);
      return mutation ? { status: "idle", data: null, error: null } : null;
    },
    functions: FUNCTIONS as EvaluationContext["functions"],
    actions: schema.actions,
  };
  const runtimeErrors: OpenUIError[] = [];
  const tree = evaluateRoot(result, { ctx, library, store, errors: runtimeErrors });
  const errorObjects = [
    ...result.meta.errors.map((error) => ({ source: "parser", ...error, path: error.path || undefined })),
    ...runtimeErrors,
  ];
  return {
    tree,
    root: summarize(tree, (ast) => evaluate(ast as never, ctx)),
    errors: errorObjects.map(({ code, statementId }) => ({ code, statementId })),
    errorObjects,
    unresolved: result.meta.unresolved,
    orphans: result.meta.orphaned,
    incomplete: result.meta.incomplete,
    state: json(result.stateDeclarations ?? {}),
  };
}

function claims(expected: Dict[], actual: object[]): boolean {
  const pool = [...actual] as Dict[];
  return [...expected]
    .sort((a, b) => Object.keys(b).length - Object.keys(a).length)
    .every((entry) => {
      const index = pool.findIndex((item) =>
        Object.entries(entry).every(([key, value]) => same(value, item[key] ?? null)),
      );
      return index !== -1 && pool.splice(index, 1).length === 1;
    });
}

const asSet = (value: unknown) => (Array.isArray(value) ? [...new Set(value)].sort() : value);
const COMPARE: Record<string, (want: unknown, got: unknown) => boolean> = {
  root: same,
  errors: (want, got) =>
    (want as Dict[]).length === (got as Dict[]).length && claims(want as Dict[], got as Dict[]),
  unresolved: (want, got) => same(asSet(want), asSet(got)),
  orphans: (want, got) => same(asSet(want), asSet(got)),
  incomplete: same,
  state: same,
  statements: same,
  errorObjects: (want, got) => claims(want as Dict[], got as Dict[]),
};
const OPTIONAL = ["state", "statements", "errorObjects"];

function check(id: string, expected: Dict, result: ParseResult, statements?: string[]): string[] {
  const actual: Dict = { ...evaluateResult(result), statements };
  const diffs = Object.entries(COMPARE)
    .filter(([key, ok]) => (key in expected || !OPTIONAL.includes(key)) && !ok(expected[key], actual[key]))
    .map(([key]) => `${key}: expected ${JSON.stringify(expected[key])}, got ${JSON.stringify(actual[key])}`);

  if (id.includes("-roundtrip-") && actual.tree) {
    const text = jsonToOpenUI(actual.tree as ElementNode, library);
    const again = evaluateResult(parse(text)).root;
    if (!same(again, expected.root)) {
      diffs.push(`roundtrip: ${JSON.stringify(text)} parses to ${JSON.stringify(again)}`);
    }
  }
  return diffs;
}

const parse = (text: string) => createParser(schema, spec.root).parse(text);

function runProgram(id: string, files: Record<string, string>): string[] {
  const expected = JSON.parse(files["expected.json"]) as Dict;
  if (files["chunks.json"]) {
    const chunks = JSON.parse(files["chunks.json"]) as string[];
    const parser = createStreamingParser(schema, spec.root);
    chunks.forEach((chunk, index) => parser.push(chunk, index === chunks.length - 1));
    return [
      ...check(id, expected, parser.getResult(true)).map((diff) => `streamed ${diff}`),
      ...check(id, expected, parse(chunks.join(""))).map((diff) => `batch ${diff}`),
    ];
  }
  const patch = files["patch.oui"];
  if (patch === undefined) return check(id, expected, parse(files["input.oui"]));
  const merged = mergeStatements(files["input.oui"], patch);
  const statements = merged.split("\n").flatMap((line) => /^(\$?\w+)\s*=(?!=)/.exec(line)?.[1] ?? []);
  return check(id, expected, parse(merged), statements);
}

function runValidation(files: Record<string, string>): string[] {
  const { cases } = JSON.parse(files["validation.json"]) as {
    cases: { rules: unknown; value: unknown; valid: boolean }[];
  };
  return cases.flatMap(({ rules, value, valid }, index) => {
    const error = validate(value, parseStructuredRules(rules));
    if ((error === undefined) === valid) return [];
    return [`case ${index} ${JSON.stringify(rules)} ${JSON.stringify(value)}: got ${JSON.stringify(error)}`];
  });
}

function areas(): string[] {
  return readdirSync(rootDir, { withFileTypes: true })
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort();
}

function cases(area: string): string[] {
  return readdirSync(join(rootDir, area), { withFileTypes: true })
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort();
}

function finalResult(files: Record<string, string>): ParseResult {
  if (files["chunks.json"]) return parse((JSON.parse(files["chunks.json"]) as string[]).join(""));
  if (files["patch.oui"] !== undefined) return parse(mergeStatements(files["input.oui"], files["patch.oui"]));
  return parse(files["input.oui"]);
}

/** Every rendered fixture with a root must layout without unknown components or overlap. */
function rendererDiffs(files: Record<string, string>): string[] {
  if (files["validation.json"]) return [];
  const expected = JSON.parse(files["expected.json"]) as Dict;
  if (expected.root == null) return [];
  try {
    const rendered = renderTree(evaluateResult(finalResult(files)).tree);
    const diffs: string[] = [];
    if (rendered.unknown.length) diffs.push(`unknown ${rendered.unknown.join(", ")}`);
    const overlap = cellConflicts(rendered.ops);
    if (overlap.length) diffs.push(`overlap ${overlap.slice(0, 4).join("; ")}`);
    return diffs;
  } catch (error) {
    return [`threw ${error instanceof Error ? error.message : String(error)}`];
  }
}

let failed = 0;
let passed = 0;
let rendererPass = 0;
let rendererFail = 0;
const sheet = { l1Pass: 0, l1Fail: 0, l2Pass: 0, l2Fail: 0 };
for (const area of areas()) {
  let areaPass = 0;
  let areaFail = 0;
  for (const name of cases(area)) {
    const id = `${area}/${name}`;
    const folder = join(rootDir, id);
    const files = Object.fromEntries(
      readdirSync(folder).map((file) => [file, readFileSync(join(folder, file), "utf8")]),
    );
    const diffs = files["validation.json"] ? runValidation(files) : runProgram(id, files);
    const rendered = rendererDiffs(files);
    if (rendered.length) {
      rendererFail += 1;
      console.error(`FAIL render ${id}`);
      for (const diff of rendered) console.error(`  ${diff}`);
    } else if (!files["validation.json"] && (JSON.parse(files["expected.json"]) as Dict).root != null) {
      rendererPass += 1;
    }
    if (!files["validation.json"]) {
      const l1 = await sheetLevel1({ id, files }, spec);
      if (l1.length) {
        sheet.l1Fail += 1;
        console.error(`FAIL sheet L1 ${id}`);
        for (const diff of l1) console.error(`  ${diff}`);
      } else sheet.l1Pass += 1;
    }
    if (files["interactions.json"]) {
      const l2 = await sheetLevel2({ id, files }, spec);
      if (l2.length) {
        sheet.l2Fail += 1;
        console.error(`FAIL sheet L2 ${id}`);
        for (const diff of l2) console.error(`  ${diff}`);
      } else sheet.l2Pass += 1;
    }
    if (diffs.length || rendered.length) {
      areaFail += 1;
      failed += 1;
      console.error(`FAIL ${id}`);
      for (const diff of diffs) console.error(`  ${diff}`);
    } else {
      areaPass += 1;
      passed += 1;
    }
  }
  console.log(`${area}: ${areaPass} pass, ${areaFail} fail`);
}

console.log(`L1 through lang-core: ${passed} pass, ${failed} fail`);
console.log(`L1 renderer layout: ${rendererPass} pass, ${rendererFail} fail`);
console.log(`L1 through the session and the sheet: ${sheet.l1Pass} pass, ${sheet.l1Fail} fail`);
console.log(`L2 through the session and the sheet: ${sheet.l2Pass} pass, ${sheet.l2Fail} fail`);
const stampPath = resolve("src/generated/conformance.json");
mkdirSync(dirname(stampPath), { recursive: true });
writeFileSync(
  stampPath,
  `${JSON.stringify({ passed, failed, rendererPassed: rendererPass, rendererFailed: rendererFail, sheetL1Passed: sheet.l1Pass, sheetL1Failed: sheet.l1Fail, sheetL2Passed: sheet.l2Pass, sheetL2Failed: sheet.l2Fail }, null, 2)}\n`,
);
if (failed || rendererFail || sheet.l1Fail || sheet.l2Fail) process.exit(1);
