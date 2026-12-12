import {
  createStore,
  createStreamingParser,
  evaluate,
  evaluateRoot,
  type EvaluationContext,
  type ParseResult,
} from "@openuidev/lang-core";
import { excelLibrary } from "../library/excel";
import { applyFrame } from "../office/apply";
import type { ExcelHost } from "../office/types";
import { renderTree } from "../render/layout";
import { diffOps, type Op } from "../render/ops";

export interface SessionOptions {
  sheetName?: string;
  /** Apply at most once per interval while chunks are arriving. The last chunk always applies. */
  intervalMs?: number;
  onFrame?: () => void;
}

export interface Session {
  replay(chunks: string[]): Promise<void>;
  /** Push one streamed piece. Resolves after the apply it schedules, if any. */
  push(chunk: string, isLast: boolean): Promise<void>;
}

export function createSession(host: ExcelHost, options: SessionOptions = {}): Session {
  const interval = options.intervalMs ?? 200;
  const parser = createStreamingParser(excelLibrary.toJSONSchema(), excelLibrary.root);
  const store = createStore();
  let lastOps: Op[] = [];
  let timer: ReturnType<typeof setTimeout> | null = null;
  let waiters: Array<() => void> = [];

  function draw(result: ParseResult) {
    store.initialize(result.stateDeclarations ?? {}, {});
    const ctx: EvaluationContext = {
      getState: (name) => store.get(name) ?? null,
      resolveRef: (name) => {
        const query = result.queryStatements.find((item) => item.statementId === name);
        if (query) return query.defaultsAST ? evaluate(query.defaultsAST, ctx) : null;
        if (result.mutationStatements.some((item) => item.statementId === name)) {
          return { status: "idle", data: null, error: null };
        }
        return null;
      },
    };
    return renderTree(evaluateRoot(result, { ctx, library: excelLibrary, store }), {
      state: store.getSnapshot(),
    });
  }

  async function flush(final: boolean): Promise<void> {
    const frame = draw(parser.getResult(final));
    const diff = diffOps(lastOps, frame.ops);
    await applyFrame(host, diff, frame, options.sheetName);
    lastOps = frame.ops;
    options.onFrame?.();
  }

  function finishWaiters(): void {
    const pending = waiters;
    waiters = [];
    for (const resolve of pending) resolve();
  }

  return {
    async replay(chunks: string[]) {
      for (let index = 0; index < chunks.length; index++) {
        const last = index === chunks.length - 1;
        parser.push(chunks[index], last);
        await flush(last);
        if (!last && interval > 0) await new Promise((resolve) => setTimeout(resolve, interval));
      }
    },
    push(chunk: string, isLast: boolean) {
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
  };
}
