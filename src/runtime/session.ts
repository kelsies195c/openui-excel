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
  type ToolProvider,
} from "@openuidev/lang-core";
import { excelRenderer, type RendererLibrary } from "../library/renderers";
import { isoDate } from "../render/openui-paint";
import { parseWithPending, pendingLibrary, pendingNames } from "../render/pending";
import { applyFrame, describeError, resetSheet, type DrawTarget } from "../office/apply";
import { createOwnedSheet, findOwned, saveProgram } from "../office/registry";
import type { EventHandle, ExcelHost, ExcelSheet } from "../office/types";
import { parseAddress, toA1 } from "../render/address";
import { applyFormulas, statementExprs } from "../render/formula";
import { renderTree } from "../render/layout";
import { diffOps, type BindingOp, type ButtonOp, type ClickEffect, type Op, type RenderResult } from "../render/ops";
import { createTools } from "./tools";

export interface FrameInfo {
  /** Milliseconds spent in Excel.run for this frame. */
  ms: number;
  ops: number;
  final: boolean;
}

export interface SessionOptions {
  /** An owned sheet to draw on. Without one, the first draw creates a new `OpenUI n` sheet. */
  sheetId?: string;
  /** Apply at most once per interval while chunks are arriving. The last chunk always applies. */
  intervalMs?: number;
  /** Wait this long after a source-cell edit before re-reading `read_range` queries. */
  sourceDebounceMs?: number;
  onFrame?: (info: FrameInfo) => void;
  onAction?: (event: ActionEvent) => void;
  /** A frame that failed in the background. The next frame redraws from a clean region. */
  onError?: (message: string) => void;
  /** Excel refused a frame and the session redrew the sheet from scratch, which worked. */
  onRecovered?: (message: string) => void;
  /** The component set and its functions. Defaults to the add-in's own library. */
  library?: RendererLibrary;
  /** Tools for Query and Mutation. Defaults to the add-in's (read_range and the demo tools). */
  tools?: ToolProvider;
  /** Grey placeholders for references that have not streamed yet. On by default. */
  placeholders?: boolean;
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
  /** Draw a saved program from scratch, for a sheet a reloaded pane has not drawn yet. */
  restore(program: string): Promise<void>;
  /**
   * Take over a sheet a reloaded pane drew earlier, without drawing it again: the saved program,
   * the values a person typed into its inputs, and the handlers. Falls back to restore when the
   * sheet does not look like the program.
   */
  attach(program: string): Promise<void>;
  /** The owned sheet this session draws on, once it has one. */
  target(): DrawTarget | null;
  /** Fields the program reads from a range that has no such column. */
  warnings(): string[];
  /** Remove every event handler and stop drawing. A disposed session does nothing. */
  dispose(): Promise<void>;
  /** Event handlers this session holds: its own sheet's, and one per source sheet. */
  handlerCount(): number;
  /** What the last frame drew: its ops and the statement anchors. */
  frame(): RenderResult | null;
  /** The state store: `$variables` and form fields. */
  state(): Record<string, unknown>;
}

const PARK = toA1(0, 0);
/** The column right of everything the layout draws. */
const PARK_COL = 12;

export function createSession(host: ExcelHost, options: SessionOptions = {}): Session {
  const interval = options.intervalMs ?? 250;
  const lib = options.library ?? excelRenderer;
  const library = lib.library;
  const schema = library.toJSONSchema();
  const makeTools = () => options.tools ?? createTools(host);
  const showPending = options.placeholders !== false;
  let parser = createStreamingParser(schema, library.root);
  let store: Store = createStore();
  let queries: QueryManager = createQueryManager(makeTools());
  /** Local view state: open tabs and accordion items. */
  let ui: Record<string, string> = {};
  let lastFrame: RenderResult | null = null;
  /** What the sheet shows. null means unknown: the next frame resets the region and draws everything. */
  let lastOps: Op[] | null = null;
  let target: DrawTarget | null = null;
  let watched = false;
  let ownHandles: EventHandle[] = [];
  const sourceHandles = new Map<string, EventHandle>();
  let disposed = false;
  let savedProgram = "";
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
    queries = createQueryManager(makeTools());
    queries.subscribe(onQueries);
    store = createStore();
    parser = createStreamingParser(schema, library.root);
    source = "";
    ended = false;
    lastOps = null;
    ui = {};
  }

  function contextFor(result: ParseResult): EvaluationContext {
    const ctx: EvaluationContext = {
      // Library functions (@Pow, @Pmt, @Distinct, @Upper) evaluate only when the context carries them.
      functions: lib.functions,
      actions: (schema as { actions?: EvaluationContext["actions"] }).actions,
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

  /** Number formats of the columns the program reads, so a $ column stays $ on the dashboard. */
  function sourceFormats(result: ParseResult): Record<string, string> {
    const formats: Record<string, string> = {};
    for (const query of result.queryStatements) {
      const data = queries.getResult(query.statementId) as { formats?: Record<string, string> } | null;
      if (data?.formats) Object.assign(formats, data.formats);
    }
    return formats;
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

  function compute(final: boolean): RenderResult {
    const result = parser.getResult(final);
    store.initialize(result.stateDeclarations ?? {}, {});
    const ctx = contextFor(result);
    prepare(result, ctx);
    // Mid-stream, references that have not arrived keep their slot as a placeholder.
    const pending = !final && showPending ? pendingNames(result, source) : [];
    const drawn = pending.length ? parseWithPending(source, pending, schema, library.root) : result;
    const root = evaluateRoot(drawn, { ctx, library: pending.length ? pendingLibrary(library) : library, store });
    const frame = renderTree(root, { state: store.getSnapshot(), formats: sourceFormats(result), library: lib.kind, ui });
    const cells = new Map<string, string>();
    for (const op of frame.ops) {
      if (op.kind === "binding" && op.target && op.key === undefined && op.control !== "checkbox") cells.set(op.target, toA1(op.row, op.col));
    }
    applyFormulas(frame.ops, frame.anchors, result.root, { cells, resolve: statementExprs(source) });
    return frame;
  }

  async function draw(final: boolean, recovering = false): Promise<void> {
    if (disposed) return;
    const frame = compute(final);
    const started = Date.now();
    try {
      if (lastOps === null || target === null) {
        let id = target?.id ?? options.sheetId;
        if (!id) id = (await createOwnedSheet(host)).id;
        target = await resetSheet(host, id);
        lastOps = [];
      }
      const diff = diffOps(lastOps, frame.ops);
      if (diff.added.length + diff.updated.length + diff.removed.length === 0) {
        lastFrame = frame;
        await afterDraw(final);
        return;
      }
      await applyFrame(host, diff, frame, target, watch);
      lastOps = frame.ops;
      lastFrame = frame;
    } catch (error) {
      lastOps = null;
      if (recovering || disposed) throw error;
      // Excel refused part of the frame. Start the sheet over and draw everything once more,
      // so the buttons and inputs line up with what is on the sheet again.
      await draw(final, true);
      options.onRecovered?.(describeError(error));
      return;
    }
    options.onFrame?.({ ms: Date.now() - started, ops: frame.ops.length, final });
    await afterDraw(final);
  }

  async function afterDraw(final: boolean): Promise<void> {
    await watchSources().catch(report);
    if (final && ended && target && source !== savedProgram) {
      savedProgram = source;
      await saveProgram(host, target.slot, source).catch(report);
    }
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
    if (key === watchedSources || disposed) return;
    watchedSources = key;
    // Sheets the program no longer reads lose their handler.
    const stale = [...sourceHandles.keys()].filter((name) => !names.has(name));
    if (stale.length) {
      const handles = stale.map((name) => sourceHandles.get(name)!);
      for (const name of stale) sourceHandles.delete(name);
      await host.release(handles);
    }
    for (const name of names) {
      if (sourceHandles.has(name)) continue;
      await host.run(async (context) => {
        const sheet = context.workbook.worksheets.getItemOrNullObject(name);
        sheet.load("isNullObject");
        await context.sync();
        if (sheet.isNullObject) return;
        // The render never writes this sheet. A scripted edit is still a real change.
        const handle = sheet.onChanged.add(() => {
          if (!disposed) scheduleSource();
        });
        await context.sync();
        sourceHandles.set(name, handle);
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
      // Yield first, so `running` is set before draw starts: evaluating queries inside draw can
      // call flush again synchronously, and that call must join this one, not start a second draw.
      await null;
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

  /** One selection and one change handler on the session's own sheet, for its whole life. */
  function watch(sheet: ExcelSheet): void {
    if (watched || disposed) return;
    watched = true;
    ownHandles = [
      sheet.onSelectionChanged.add((event) => {
        if (disposed) return;
        pending = onSelect(event.address).catch(report);
      }),
      sheet.onChanged.add((event) => {
        // Our own writes fire this too. Only a person's edit should reach the store.
        if (disposed || event.triggerSource === "ThisLocalAddin") return;
        pending = onEdit(event.address, event.details).catch(report);
      }),
    ];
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
    if (button.effect) applyEffect(button.effect);
    else {
      const result = parser.getResult(true);
      const ctx = contextFor(result);
      await runAction(button.label, button.form, button.action, ctx, result);
    }
    await flush(true);
    await park();
  }

  /** A click that changes the sheet's own state: the open tab, a radio item, a chip. */
  function applyEffect(effect: ClickEffect): void {
    if (effect.kind === "ui") {
      ui = { ...ui, [effect.key]: effect.value };
      return;
    }
    const currentValue = effect.target ? store.get(effect.target) : fieldValue(effect.form, effect.field);
    let next = effect.value;
    if (effect.toggle) {
      const list = Array.isArray(currentValue) ? currentValue : currentValue == null || currentValue === "" ? [] : [currentValue];
      next = list.includes(effect.value) ? list.filter((item) => item !== effect.value) : [...list, effect.value];
    }
    if (effect.target) store.set(effect.target, next);
    else setFieldValue(effect.form, effect.componentType, effect.field, next);
  }

  /** As react-lang's getFieldValue: a form field is `{ value, componentType }` under its name, or under its form's. */
  function fieldValue(form: string | undefined, name: string): unknown {
    const scope = form ? store.get(form) : undefined;
    const raw = form ? (scope && typeof scope === "object" && !Array.isArray(scope) ? (scope as Record<string, unknown>)[name] : undefined) : store.get(name);
    return raw && typeof raw === "object" && !Array.isArray(raw) && "value" in raw ? (raw as { value: unknown }).value : raw;
  }

  /** As react-lang's setFieldValue. */
  function setFieldValue(form: string | undefined, componentType: string | undefined, name: string, value: unknown): void {
    const wrapped = { value, componentType };
    if (!form) {
      store.set(name, wrapped);
      return;
    }
    const raw = store.get(form);
    const data = raw && typeof raw === "object" && !Array.isArray(raw) ? (raw as Record<string, unknown>) : {};
    store.set(form, { ...data, [name]: wrapped });
  }

  async function onEdit(address: string, details?: { valueAfter?: unknown }): Promise<void> {
    const at = hit(address);
    if (!at || !lastOps) return;
    const binding = lastOps.find(
      (op): op is BindingOp =>
        op.kind === "binding" &&
        (op.control === "table" && op.table
          ? at.row >= op.table.row && at.row < op.table.row + op.table.ids.length && at.col >= op.table.col && at.col < op.table.col + op.table.keys.length
          : op.row === at.row && op.col === at.col),
    );
    if (!binding) return;
    const raw = details && "valueAfter" in details ? details.valueAfter : await readCell(at.row, at.col);
    const previous = binding.target ? store.get(binding.target) : fieldValue(binding.form, binding.field);
    const next = editedValue(previous, raw, binding, at);
    if (Object.is(next, previous)) return;
    if (binding.target) store.set(binding.target, next);
    else setFieldValue(binding.form, binding.componentType, binding.field, next);
    await flush(true);
  }

  async function readCell(row: number, col: number): Promise<unknown> {
    if (!target) return null;
    const name = target.id;
    return host.run(async (context) => {
      const range = context.workbook.worksheets.getItem(name).getRangeByIndexes(row, col, 1, 1);
      range.load("values");
      await context.sync();
      return range.values[0]?.[0] ?? null;
    });
  }

  /**
   * Move the selection to the title, so the same button cell can be clicked again. When A1 is
   * itself a button (a program whose first child is one), park just right of the drawn columns.
   */
  async function park(): Promise<void> {
    if (!target || disposed) return;
    const id = target.id;
    const busy = (lastOps ?? []).some((op) => op.kind === "button" && op.row === 0 && op.col === 0);
    await host.run(async (context) => {
      context.workbook.worksheets.getItem(id).getRangeByIndexes(0, busy ? PARK_COL : 0, 1, 1).select();
      await context.sync();
    });
  }

  /** The fields an action reports: the form's own, or the whole store, as react-lang's getFormPayload. */
  function formPayload(form?: string): Record<string, unknown> {
    if (form) {
      const raw = store.get(form);
      if (raw && typeof raw === "object" && !Array.isArray(raw)) return { [form]: raw };
    }
    return store.getSnapshot();
  }

  /**
   * A button click, as react-lang's triggerAction: steps run in order, form state is read per step,
   * a failed mutation stops the plan, and a button with no action continues the conversation with its label.
   */
  async function runAction(label: string, form: string | undefined, action: unknown, ctx: EvaluationContext, result: ParseResult): Promise<void> {
    const emit = (event: Omit<ActionEvent, "formState" | "formName">) =>
      options.onAction?.({ ...event, formState: formPayload(form), formName: form } as ActionEvent);
    const plan = action as ActionPlan | null;
    if (!plan || !Array.isArray(plan.steps)) {
      emit({ type: "continue_conversation", params: {}, humanFriendlyMessage: label });
      return;
    }
    for (const step of plan.steps) {
      if (!(await runStep(step, ctx, result, emit))) return;
    }
  }

  async function runStep(
    step: ActionStep,
    ctx: EvaluationContext,
    result: ParseResult,
    emit: (event: Omit<ActionEvent, "formState" | "formName">) => void,
  ): Promise<boolean> {
    if (step.type === "set") {
      store.set(step.target, evaluate(step.valueAST, ctx));
      return true;
    }
    if (step.type === "reset") {
      const decls = result.stateDeclarations ?? {};
      for (const target of step.targets) store.set(target, decls[target] ?? null, { pristine: true });
      return true;
    }
    if (step.type === "open_url") {
      emit({ type: "open_url", params: { url: step.url }, humanFriendlyMessage: "" });
      return true;
    }
    if (step.type === "continue_conversation") {
      emit({ type: "continue_conversation", params: step.context !== undefined ? { context: step.context } : {}, humanFriendlyMessage: step.message });
      return true;
    }
    if (step.type === "custom_action") {
      emit({ type: step.name, params: step.params, humanFriendlyMessage: "" });
      return true;
    }
    if (step.type === "run" && step.refType === "mutation") {
      const found = result.mutationStatements.find((item) => item.statementId === step.statementId);
      const args = found?.argsAST ? evaluate(found.argsAST, ctx) : {};
      const record = args && typeof args === "object" ? (args as Record<string, unknown>) : {};
      return (await queries.fireMutation(step.statementId, record)) !== false;
    }
    if (step.type === "run") queries.invalidate([step.statementId]);
    return true;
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
      // Mid-stream this redraws the stream as it stands; it does not end it.
      await flush(ended);
    },
    async begin() {
      restart();
      await flush(false);
    },
    async restore(program: string) {
      restart();
      source = program;
      savedProgram = program;
      parser.push(program, true);
      ended = true;
      await flush(true);
    },
    async attach(program: string) {
      restart();
      source = program;
      savedProgram = program;
      parser.push(program, true);
      ended = true;
      const id = options.sheetId;
      const owned = id ? await findOwned(host, id) : null;
      if (!owned) throw new Error("This sheet is not one OpenUI drew.");
      let frame = compute(true);
      const bindings = frame.ops.filter((op): op is BindingOp => op.kind === "binding");
      const shown = await host.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(owned.id);
        const title = sheet.getRangeByIndexes(0, 0, 1, 1);
        title.load("values");
        const ranges = bindings.map((op) => {
          const range = sheet.getRangeByIndexes(op.row, op.col, 1, 1);
          range.load("values");
          return range;
        });
        await context.sync();
        return { title: title.values[0]?.[0], values: ranges.map((range) => range.values[0]?.[0] ?? null) };
      });
      const expected = frame.ops.find((op) => op.kind === "cell" && op.row === 0 && op.col === 0);
      if (!expected || expected.kind !== "cell" || shown.title !== expected.value) {
        // Someone changed the sheet by hand. Draw it again rather than guess.
        target = { id: owned.id, name: owned.name, slot: owned.slot };
        lastOps = null;
        await flush(true);
        return;
      }
      bindings.forEach((op, index) => {
        if (!op.target || op.key !== undefined || op.control === "table") return;
        const next = coerce(store.get(op.target), shown.values[index], op);
        if (next !== "" && next != null) store.set(op.target, next);
      });
      frame = compute(true);
      target = { id: owned.id, name: owned.name, slot: owned.slot };
      lastOps = frame.ops;
      await host.run(async (context) => {
        watch(context.workbook.worksheets.getItem(owned.id));
        await context.sync();
      });
      await watchSources().catch(report);
      // Query results arrive later and redraw only what they change.
      await flush(true);
    },
    target() {
      return target;
    },
    warnings() {
      return fieldWarnings(source, (name) => {
        const result = queries.getResult(name) as { address?: unknown; headers?: unknown } | null;
        if (!result || !Array.isArray(result.headers) || result.headers.length === 0) return null;
        return { address: String(result.address ?? name), headers: result.headers.map(String) };
      });
    },
    async dispose() {
      if (disposed) return;
      disposed = true;
      if (timer) clearTimeout(timer);
      timer = null;
      if (sourceTimer) clearTimeout(sourceTimer);
      sourceTimer = null;
      releaseWaiters();
      queries.dispose();
      const handles = [...ownHandles, ...sourceHandles.values()];
      ownHandles = [];
      sourceHandles.clear();
      await host.release(handles);
    },
    handlerCount() {
      return ownHandles.length + sourceHandles.size;
    },
    frame() {
      return lastFrame;
    },
    state() {
      return store.getSnapshot();
    },
    errors() {
      const names = Object.keys((schema as { $defs?: object }).$defs ?? {});
      return [...enrichErrors(parser.getResult(ended).meta.errors, schema, names), ...(ended ? undeclaredState(source) : [])];
    },
    program() {
      return source;
    },
    async applyPatch(patch: string) {
      const before = mergeStatements(source, "");
      source = mergeStatements(source, patch);
      const changed = changedStatements(before, source);
      parser = createStreamingParser(schema, library.root);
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
    } else if (name && line.trim()) body += `\n${line}`;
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

/**
 * The new value after a person edited a bound cell: a checkbox's key in its record, a slider's
 * first number, one end of a date range, a cell of an editable table, or the plain value.
 */
function editedValue(previous: unknown, raw: unknown, binding: BindingOp, at: { row: number; col: number }): unknown {
  if (binding.control === "table" && binding.table) {
    const rows = Array.isArray(previous) ? (previous as { id?: unknown; values?: unknown[] }[]) : [];
    const r = at.row - binding.table.row;
    const c = at.col - binding.table.col;
    const kind = binding.table.keys[c];
    const value = kind === "date-single" && typeof raw === "number" ? isoDate(raw) : kind === "number" && typeof raw !== "number" ? Number(raw) : raw;
    const base = rows.length ? rows : binding.table.ids.map((id) => ({ id, values: [] as unknown[] }));
    return base.map((entry, index) => {
      if (index !== r) return entry;
      const values = [...(entry.values ?? [])];
      values[c] = value;
      return { ...entry, values };
    });
  }
  if (binding.control === "checkbox") {
    const record = previous && typeof previous === "object" && !Array.isArray(previous) ? (previous as Record<string, unknown>) : {};
    const checked = raw === true || String(raw).toUpperCase() === "TRUE";
    return { ...record, [String(binding.key)]: checked };
  }
  if (binding.control === "date") {
    const iso = typeof raw === "number" ? isoDate(raw) : String(raw ?? "");
    if (typeof binding.key !== "number") return iso;
    const list = Array.isArray(previous) ? [...previous] : [null, null];
    list[binding.key] = iso;
    return list;
  }
  if (binding.control === "number" && typeof binding.key === "number") {
    const numeric = typeof raw === "number" ? raw : Number(String(raw).replaceAll(/[$,]/g, ""));
    const list = Array.isArray(previous) ? [...previous] : [];
    list[binding.key] = Number.isFinite(numeric) ? numeric : raw;
    return list;
  }
  if (binding.control === "number") {
    const numeric = typeof raw === "number" ? raw : Number(String(raw).replaceAll(/[$,]/g, ""));
    return Number.isFinite(numeric) ? numeric : raw;
  }
  return coerce(previous, raw, binding);
}

function coerce(previous: unknown, raw: unknown, binding: BindingOp): unknown {
  // A text field stays text: typing 42 into a search box is "42". A numeric default takes numbers.
  if (typeof previous === "string" && typeof raw === "number" && binding.control === "input" && !/^\s*-?\d+(\.\d+)?\s*$/.test(previous)) return String(raw);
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

/**
 * Fields a program reads from a `read_range` result that the range does not have. A typo such as
 * `data.rows.Price` on a sheet whose header is `price` would otherwise read as empty and draw zeros.
 */
/**
 * `$name` read but never declared: it evaluates to nothing, so its cell stays blank. Models write
 * `$remaining` for a computed `remaining = ...`. Reported as an error so the repair turn fixes it.
 */
export function undeclaredState(source: string): OpenUIError[] {
  const statements = statementMap(source);
  const declared = new Set([...statements.keys()].filter((name) => name.startsWith("$")));
  const errors: OpenUIError[] = [];
  for (const [name, body] of statements) {
    if (name.startsWith("$") && /^\$\w+\s*=\s*(Query|Mutation)\(/.test(body)) {
      errors.push({
        source: "runtime",
        code: "runtime-error",
        statementId: name,
        message: `${name} holds a ${/Query/.test(body) ? "Query" : "Mutation"}, but $ is only for values a person changes, so it never runs.`,
        hint: `Name it ${name.slice(1)} = ..., and read it as ${name.slice(1)}.rows everywhere.`,
      } as OpenUIError);
      continue;
    }
    const expression = body.slice(body.indexOf("=") + 1).replace(/"(?:[^"\\]|\\.)*"/g, '""');
    if (new RegExp(`(^|[^\\w$.])${name.replace("$", "\\$")}\\b`).test(expression) && !name.startsWith("$")) {
      errors.push({
        source: "runtime",
        code: "runtime-error",
        statementId: name,
        message: `${name} uses itself, so it has no value.`,
        hint: "Compute the first step under a new name and build this statement from it.",
      } as OpenUIError);
    }
    const missing = [...new Set(body.replace(/"(?:[^"\\]|\\.)*"/g, '""').match(/\$[A-Za-z_]\w*/g) ?? [])].filter((ref) => !declared.has(ref));
    for (const ref of missing) {
      const plain = ref.slice(1);
      errors.push({
        source: "runtime",
        code: "runtime-error",
        statementId: name,
        message: `${ref} is never declared, so it is empty.`,
        hint: statements.has(plain) ? `Use ${plain} (the computed statement), not ${ref}.` : `Declare it, e.g. ${ref} = 0, or use a computed statement.`,
      } as OpenUIError);
    }
  }
  return errors;
}

export function fieldWarnings(
  source: string,
  columnsOf: (query: string) => { address: string; headers: string[] } | null,
): string[] {
  const statements = statementMap(source);
  const queries = [...statements].filter(([, body]) => /Query\(\s*"read_range"/.test(body)).map(([name]) => name);
  const warnings: string[] = [];
  for (const query of queries) {
    const columns = columnsOf(query);
    if (!columns) continue;
    const known = new Set(columns.headers);
    // Names that hold rows of this query: `shown = $r == "All" ? data.rows : @Filter(data.rows, ...)`.
    const aliases = new Set<string>();
    const mentions = (body: string) =>
      new RegExp(`\\b${query}\\.rows\\b`).test(body) || [...aliases].some((alias) => new RegExp(`\\b${alias}\\b`).test(body));
    for (let pass = 0; pass < 4; pass++) {
      for (const [name, body] of statements) {
        const expr = body.slice(body.indexOf("=") + 1);
        if (!aliases.has(name) && name !== query && mentions(expr) && !/^\s*[A-Z]\w*\(/.test(expr.trim()) ) aliases.add(name);
      }
    }
    const used = new Set<string>();
    const sources = [`${query}\\.rows`, ...[...aliases].map((alias) => alias)];
    for (const [, body] of statements) {
      for (const head of sources) {
        for (const match of body.matchAll(new RegExp(`\\b${head}\\.([A-Za-z_][\\w]*)`, "g"))) used.add(match[1]);
      }
      for (const match of body.matchAll(/@(?:Filter|Sort)\(\s*([^,()]+),\s*"([^"]+)"/g)) {
        if (mentions(match[1]) || sources.some((head) => new RegExp(`\\b${head}\\b`).test(match[1]))) used.add(match[2]);
      }
      for (const match of body.matchAll(/@Each\(\s*([^,]+),\s*"([A-Za-z_]\w*)"/g)) {
        if (!mentions(match[1])) continue;
        for (const field of body.matchAll(new RegExp(`\\b${match[2]}\\.([A-Za-z_][\\w]*)`, "g"))) used.add(field[1]);
      }
    }
    used.delete("rows");
    used.delete("length");
    for (const field of used) {
      if (known.has(field)) continue;
      warnings.push(`"${field}" is not a column of ${columns.address}. Columns: ${columns.headers.join(", ")}.`);
    }
  }
  return warnings;
}

export { PARK };
