import {
  createQueryManager,
  createStore,
  createStreamingParser,
  enrichErrors,
  evaluate,
  evaluateRoot,
  mergeStatements,
  type ActionEvent,
  type ActionPlan,
  type ActionStep,
  type EvaluationContext,
  type OpenUIError,
  type ParseResult,
  type QueryManager,
  type Store,
} from "@openuidev/lang-core";
import { excelLibrary } from "../library/excel";
import { applyFrame, describeError, resetSheet } from "../office/apply";
import type { ExcelHost, ExcelSheet } from "../office/types";
import { parseAddress, toA1 } from "../render/address";
import { applyFormulas, statementExprs } from "../render/formula";
import { renderTree } from "../render/layout";
import { diffOps, type BindingOp, type ButtonOp, type Op } from "../render/ops";
import { createTools } from "./tools";

export interface FrameInfo {
  /** Milliseconds spent in Excel.run for this frame. */
  ms: number;
  ops: number;
  final: boolean;
}

export interface SessionOptions {
  sheetName?: string;
  /** Apply at most once per interval while chunks are arriving. The last chunk always applies. */
  intervalMs?: number;
  /** Wait this long after a source-cell edit before re-reading `read_range` queries. */
  sourceDebounceMs?: number;
  onFrame?: (info: FrameInfo) => void;
  onAction?: (event: ActionEvent) => void;
  /** A frame that failed in the background. The next frame redraws from a clean region. */
  onError?: (message: string) => void;
}

export interface Session {
  replay(chunks: string[]): Promise<void>;
  /**
   * Push one streamed piece. A middle piece schedules a throttled frame and resolves after it; its
   * errors go to onError. The last piece applies at once and rejects if Excel refuses the frame.
   */
  push(chunk: string, isLast: boolean): Promise<void>;
  /** Wait until edits and tool calls have settled and the sheet shows their results. */
  idle(): Promise<void>;
  /** Drop the current program and clear what the last render drew on the sheet. */
  begin(): Promise<void>;
  /** Parser and validation errors for the current program, with hints for a model. */
  errors(): OpenUIError[];
  /** The program currently on the sheet. */
  program(): string;
  /** Merge a patch into the program and draw the result. Returns the statement names that changed. */
  applyPatch(patch: string): Promise<string[]>;
}

const PARK = toA1(0, 12);

export function createSession(host: ExcelHost, options: SessionOptions = {}): Session {
  const interval = options.intervalMs ?? 250;
  let parser = createStreamingParser(excelLibrary.toJSONSchema(), excelLibrary.root);
  let store: Store = createStore();
  let queries: QueryManager = createQueryManager(createTools(host));
  /** What the sheet shows. null means unknown: the next frame resets the region and draws everything. */
  let lastOps: Op[] | null = null;
  let sheetName: string | null = null;
  let watchedSheet: string | null = null;
  let source = "";
  let ended = false;
  let running: Promise<void> | null = null;
  let again = false;
  let timer: ReturnType<typeof setTimeout> | null = null;
  let waiters: Array<() => void> = [];
  let pending: Promise<void> = Promise.resolve();
  let sourceTimer: ReturnType<typeof setTimeout> | null = null;
  let watchedSources = "";
  const sourceDebounce = options.sourceDebounceMs ?? 300;

  const report = (error: unknown) => {
    options.onError?.(describeError(error));
  };
  const onQueries = () => {
    flush(ended).catch(report);
  };
  queries.subscribe(onQueries);

  function restart(): void {
    if (timer) clearTimeout(timer);
    timer = null;
    if (sourceTimer) clearTimeout(sourceTimer);
    sourceTimer = null;
    releaseWaiters();
    queries.dispose();
    queries = createQueryManager(createTools(host));
    queries.subscribe(onQueries);
    store = createStore();
    parser = createStreamingParser(excelLibrary.toJSONSchema(), excelLibrary.root);
    source = "";
    ended = false;
    lastOps = null;
  }

  function contextFor(result: ParseResult): EvaluationContext {
    const ctx: EvaluationContext = {
      getState: (name) => store.get(name) ?? null,
      resolveRef: (name) => {
        if (result.queryStatements.some((item) => item.statementId === name)) return queries.getResult(name);
        const mutation = queries.getMutationResult(name);
        if (mutation) return mutation;
        if (result.mutationStatements.some((item) => item.statementId === name)) {
          return { status: "idle", data: null, error: null };
        }
        return null;
      },
    };
    return ctx;
  }

  function prepare(result: ParseResult, ctx: EvaluationContext): void {
    queries.evaluateStatements(result.queryStatements, ctx);
    queries.registerMutations(
      result.mutationStatements.map((item) => ({
        statementId: item.statementId,
        toolName: item.toolAST ? String(evaluate(item.toolAST, ctx) ?? "") : "",
      })),
    );
  }

  async function draw(final: boolean): Promise<void> {
    const result = parser.getResult(final);
    store.initialize(result.stateDeclarations ?? {}, {});
    const ctx = contextFor(result);
    prepare(result, ctx);
    const root = evaluateRoot(result, { ctx, library: excelLibrary, store });
    const frame = renderTree(root, { state: store.getSnapshot() });
    const cells = new Map<string, string>();
    for (const op of frame.ops) {
      if (op.kind === "binding") cells.set(op.target, toA1(op.row, op.col));
    }
    applyFormulas(frame.ops, frame.anchors, result.root, { cells, resolve: statementExprs(source) });
    const started = Date.now();
    try {
      if (lastOps === null || sheetName === null) {
        sheetName = await resetSheet(host, options.sheetName);
        lastOps = [];
      }
      const diff = diffOps(lastOps, frame.ops);
      if (diff.added.length + diff.updated.length + diff.removed.length === 0) {
        await watchSources().catch(report);
        return;
      }
      await applyFrame(host, diff, frame, sheetName, watch);
      lastOps = frame.ops;
    } catch (error) {
      lastOps = null;
      throw error;
    }
    options.onFrame?.({ ms: Date.now() - started, ops: frame.ops.length, final });
    await watchSources().catch(report);
  }

  function scheduleSource(): void {
    if (sourceTimer) clearTimeout(sourceTimer);
    sourceTimer = setTimeout(() => {
      sourceTimer = null;
      queries.invalidate();
    }, sourceDebounce);
  }

  /** Re-read ranges the program queries when the user edits those sheets. */
  async function watchSources(): Promise<void> {
    const result = parser.getResult(ended);
    const ctx = contextFor(result);
    const names = new Set<string>();
    for (const query of result.queryStatements) {
      const tool = query.toolAST ? String(evaluate(query.toolAST, ctx) ?? "") : "";
      if (tool !== "read_range" || !query.argsAST) continue;
      const args = evaluate(query.argsAST, ctx);
      const address = args && typeof args === "object" ? String((args as { address?: unknown }).address ?? "") : "";
      const parsed = parseAddress(address);
      if (parsed?.sheet) names.add(parsed.sheet);
    }
    const key = [...names].sort().join("|");
    if (key === watchedSources) return;
    const known = new Set(watchedSources.split("|").filter(Boolean));
    watchedSources = key;
    for (const name of names) {
      if (known.has(name)) continue;
      await host.run(async (context) => {
        const sheet = context.workbook.worksheets.getItemOrNullObject(name);
        sheet.load("isNullObject");
        await context.sync();
        if (sheet.isNullObject) return;
        // The render never writes this sheet. A scripted edit is still a real change.
        sheet.onChanged.add(() => {
          scheduleSource();
        });
        await context.sync();
      });
    }
  }

  function flush(final: boolean): Promise<void> {
    ended = ended || final;
    if (running) {
      again = true;
      return running;
    }
    running = (async () => {
      try {
        do {
          again = false;
          await draw(ended);
        } while (again);
      } finally {
        running = null;
      }
    })();
    return running;
  }

  /** At most one frame per interval. Frames that pile up behind a slow Excel.run collapse into one. */
  function schedule(): Promise<void> {
    return new Promise((resolve) => {
      waiters.push(resolve);
      if (timer) return;
      timer = setTimeout(() => {
        timer = null;
        const waiting = waiters;
        waiters = [];
        flush(false)
          .catch(report)
          .finally(() => waiting.forEach((done) => done()));
      }, interval);
    });
  }

  function releaseWaiters(): void {
    const waiting = waiters;
    waiters = [];
    for (const done of waiting) done();
  }

  function watch(sheet: ExcelSheet): void {
    if (watchedSheet === sheetName) return;
    watchedSheet = sheetName;
    sheet.onSelectionChanged.add((event) => {
      pending = onSelect(event.address).catch(report);
    });
    sheet.onChanged.add((event) => {
      // Our own writes fire this too. Only a person's edit should reach the store.
      if (event.triggerSource === "ThisLocalAddin") return;
      pending = onEdit(event.address, event.details).catch(report);
    });
  }

  function hit(address: string): { row: number; col: number } | null {
    const parsed = parseAddress(address);
    return parsed ? { row: parsed.row, col: parsed.col } : null;
  }

  async function onSelect(address: string): Promise<void> {
    const at = hit(address);
    if (!at || !lastOps) return;
    const button = lastOps.find(
      (op): op is ButtonOp =>
        op.kind === "button" &&
        at.row >= op.row &&
        at.row < op.row + op.rows &&
        at.col >= op.col &&
        at.col < op.col + op.cols,
    );
    if (!button) return;
    const result = parser.getResult(true);
    const ctx = contextFor(result);
    await runAction(button.action, ctx, result);
    await flush(true);
    await park();
  }

  async function onEdit(address: string, details?: { valueAfter?: unknown }): Promise<void> {
    const at = hit(address);
    if (!at || !lastOps) return;
    const binding = lastOps.find(
      (op): op is BindingOp => op.kind === "binding" && op.row === at.row && op.col === at.col,
    );
    if (!binding) return;
    const raw = details && "valueAfter" in details ? details.valueAfter : await readCell(binding.row, binding.col);
    const next = coerce(store.get(binding.target), raw, binding);
    if (Object.is(next, store.get(binding.target))) return;
    store.set(binding.target, next);
    await flush(true);
  }

  async function readCell(row: number, col: number): Promise<unknown> {
    if (!sheetName) return null;
    const name = sheetName;
    return host.run(async (context) => {
      const range = context.workbook.worksheets.getItem(name).getRangeByIndexes(row, col, 1, 1);
      range.load("values");
      await context.sync();
      return range.values[0]?.[0] ?? null;
    });
  }

  async function park(): Promise<void> {
    if (!sheetName) return;
    const name = sheetName;
    await host.run(async (context) => {
      context.workbook.worksheets.getItem(name).getRangeByIndexes(0, 12, 1, 1).select();
      await context.sync();
    });
  }

  async function runAction(action: unknown, ctx: EvaluationContext, result: ParseResult): Promise<void> {
    const plan = action as ActionPlan | null;
    if (!plan || !Array.isArray(plan.steps)) {
      options.onAction?.({
        type: "continue_conversation",
        params: {},
        humanFriendlyMessage: "",
        formState: store.getSnapshot(),
      });
      return;
    }
    for (const step of plan.steps) await runStep(step, ctx, result);
  }

  async function runStep(step: ActionStep, ctx: EvaluationContext, result: ParseResult): Promise<void> {
    if (step.type === "set") {
      store.set(step.target, evaluate(step.valueAST, ctx));
      return;
    }
    if (step.type === "reset") {
      const decls = result.stateDeclarations ?? {};
      for (const target of step.targets) store.set(target, decls[target] ?? null, { pristine: true });
      return;
    }
    if (step.type === "open_url") {
      options.onAction?.({
        type: "open_url",
        params: { url: step.url },
        humanFriendlyMessage: "",
        formState: store.getSnapshot(),
      });
      return;
    }
    if (step.type === "continue_conversation") {
      options.onAction?.({
        type: "continue_conversation",
        params: step.context !== undefined ? { context: step.context } : {},
        humanFriendlyMessage: step.message,
        formState: store.getSnapshot(),
      });
      return;
    }
    if (step.type === "custom_action") {
      options.onAction?.({
        type: step.name,
        params: step.params,
        humanFriendlyMessage: "",
        formState: store.getSnapshot(),
      });
      return;
    }
    if (step.type === "run" && step.refType === "mutation") {
      const found = result.mutationStatements.find((item) => item.statementId === step.statementId);
      const args = found?.argsAST ? evaluate(found.argsAST, ctx) : {};
      const record = args && typeof args === "object" ? (args as Record<string, unknown>) : {};
      await queries.fireMutation(step.statementId, record);
      return;
    }
    if (step.type === "run") queries.invalidate([step.statementId]);
  }

  return {
    async replay(chunks: string[]) {
      for (let index = 0; index < chunks.length; index++) {
        const last = index === chunks.length - 1;
        source += chunks[index];
        parser.push(chunks[index], last);
        await flush(last);
        if (!last && interval > 0) await new Promise((resolve) => setTimeout(resolve, interval));
      }
    },
    push(chunk: string, isLast: boolean) {
      source += chunk;
      parser.push(chunk, isLast);
      if (!isLast) return schedule();
      if (timer) clearTimeout(timer);
      timer = null;
      return flush(true).finally(releaseWaiters);
    },
    async idle() {
      await pending;
      for (let i = 0; i < 40 && queries.isAnyLoading(); i++) {
        await new Promise((resolve) => setTimeout(resolve, 0));
      }
      await pending;
      await flush(true);
    },
    async begin() {
      restart();
      await flush(false);
    },
    errors() {
      const schema = excelLibrary.toJSONSchema();
      const names = Object.keys(schema.$defs ?? {});
      return enrichErrors(parser.getResult(ended).meta.errors, schema, names);
    },
    program() {
      return source;
    },
    async applyPatch(patch: string) {
      const before = mergeStatements(source, "");
      source = mergeStatements(source, patch);
      const changed = changedStatements(before, source);
      parser = createStreamingParser(excelLibrary.toJSONSchema(), excelLibrary.root);
      parser.push(source, true);
      ended = true;
      await flush(true);
      return changed;
    },
  };
}

/** Statements keyed by name. A line that does not start a statement stays with the one above it. */
export function statementMap(source: string): Map<string, string> {
  const map = new Map<string, string>();
  let name = "";
  let body = "";
  const flush = () => {
    if (name) map.set(name, body);
  };
  for (const line of source.split("\n")) {
    const match = /^(\$?[A-Za-z_][\w]*)\s*=/.exec(line);
    if (match) {
      flush();
      name = match[1];
      body = line;
    } else if (name) body += `\n${line}`;
  }
  flush();
  return map;
}

/** Names whose text changed, in the order they appear in the merged program, then removals. */
export function changedStatements(before: string, after: string): string[] {
  const previous = statementMap(before);
  const next = statementMap(after);
  const names: string[] = [];
  for (const [name, body] of next) if (previous.get(name) !== body) names.push(name);
  for (const name of previous.keys()) if (!next.has(name)) names.push(name);
  return names;
}

function coerce(previous: unknown, raw: unknown, binding: BindingOp): unknown {
  if (binding.control === "select") {
    const label = String(raw ?? "");
    return binding.options?.find((option) => option.label === label)?.value ?? label;
  }
  if (typeof previous === "number") {
    const numeric = typeof raw === "number" ? raw : Number(String(raw).replaceAll(/[$,]/g, ""));
    if (Number.isFinite(numeric)) return numeric;
  }
  return raw;
}

export { PARK };
