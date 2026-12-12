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
import { applyFrame } from "../office/apply";
import type { ExcelHost, ExcelSheet } from "../office/types";
import { parseAddress, toA1 } from "../render/address";
import { applyFormulas, statementExprs } from "../render/formula";
import { renderTree } from "../render/layout";
import { diffOps, type BindingOp, type ButtonOp, type Op } from "../render/ops";
import { createTools } from "./tools";

export interface SessionOptions {
  sheetName?: string;
  /** Apply at most once per interval while chunks are arriving. The last chunk always applies. */
  intervalMs?: number;
  onFrame?: () => void;
  onAction?: (event: ActionEvent) => void;
}

export interface Session {
  replay(chunks: string[]): Promise<void>;
  /** Push one streamed piece. Resolves after the apply it schedules, if any. */
  push(chunk: string, isLast: boolean): Promise<void>;
  /** Wait until tool calls have settled and the sheet shows their results. */
  idle(): Promise<void>;
  /** Drop the current program and clear the region it drew. */
  begin(): Promise<void>;
  /** Parser and validation errors for the current program, with hints for a model. */
  errors(): OpenUIError[];
  /** Merge a patch into the program and draw the result. */
  applyPatch(patch: string): Promise<void>;
}

const PARK = toA1(0, 12);

export function createSession(host: ExcelHost, options: SessionOptions = {}): Session {
  const interval = options.intervalMs ?? 200;
  let parser = createStreamingParser(excelLibrary.toJSONSchema(), excelLibrary.root);
  let store: Store = createStore();
  let queries: QueryManager = createQueryManager(createTools(host));
  let lastOps: Op[] = [];
  let source = "";
  let ended = false;
  let applying = false;
  let again = false;
  let watched = false;
  let timer: ReturnType<typeof setTimeout> | null = null;
  let waiters: Array<() => void> = [];
  let pending: Promise<void> = Promise.resolve();

  const onQueries = () => {
    void flush(ended);
  };
  queries.subscribe(onQueries);

  function restart(): void {
    queries.dispose();
    queries = createQueryManager(createTools(host));
    queries.subscribe(onQueries);
    store = createStore();
    parser = createStreamingParser(excelLibrary.toJSONSchema(), excelLibrary.root);
    source = "";
    ended = false;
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
    const diff = diffOps(lastOps, frame.ops);
    await applyFrame(host, diff, frame, options.sheetName, (sheet) => watch(sheet));
    lastOps = frame.ops;
    options.onFrame?.();
  }

  async function flush(final: boolean): Promise<void> {
    ended = ended || final;
    if (applying) {
      again = true;
      return;
    }
    applying = true;
    try {
      do {
        again = false;
        await draw(ended);
      } while (again);
    } finally {
      applying = false;
    }
  }

  function watch(sheet: ExcelSheet): void {
    if (watched) return;
    watched = true;
    sheet.onSelectionChanged.add((event) => {
      pending = onSelect(event.address);
    });
    sheet.onChanged.add((event) => {
      pending = onEdit(event.address, event.details?.value);
    });
  }

  function hit(address: string): { row: number; col: number } | null {
    const parsed = parseAddress(address);
    return parsed ? { row: parsed.row, col: parsed.col } : null;
  }

  async function onSelect(address: string): Promise<void> {
    if (applying) return;
    const at = hit(address);
    if (!at) return;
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

  async function onEdit(address: string, value: unknown): Promise<void> {
    if (applying) return;
    const at = hit(address);
    if (!at) return;
    const binding = lastOps.find(
      (op): op is BindingOp => op.kind === "binding" && op.row === at.row && op.col === at.col,
    );
    if (!binding) return;
    store.set(binding.target, coerce(store.get(binding.target), value, binding));
    await flush(true);
  }

  async function park(): Promise<void> {
    await host.run(async (context) => {
      const sheet = options.sheetName
        ? context.workbook.worksheets.getItemOrNullObject(options.sheetName)
        : context.workbook.worksheets.getActiveWorksheet();
      sheet.getRangeByIndexes(0, 12, 1, 1).select();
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

  function finishWaiters(): void {
    const waiting = waiters;
    waiters = [];
    for (const resolve of waiting) resolve();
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
      if (isLast) {
        if (timer) clearTimeout(timer);
        timer = null;
        return flush(true).then(() => finishWaiters());
      }
      return new Promise((resolve) => {
        waiters.push(resolve);
        if (timer) return;
        timer = setTimeout(() => {
          timer = null;
          flush(false).then(() => finishWaiters());
        }, interval);
      });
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
    async applyPatch(patch: string) {
      source = mergeStatements(source, patch);
      parser = createStreamingParser(excelLibrary.toJSONSchema(), excelLibrary.root);
      parser.push(source, true);
      ended = true;
      await flush(true);
    },
  };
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
