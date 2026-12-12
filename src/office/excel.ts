import type { EventHandle, ExcelContext, ExcelHost } from "./types";

/** The real Excel.run host. Tests use the fake instead. */
export function officeHost(): ExcelHost {
  return {
    supports(set, version) {
      return Office.context.requirements.isSetSupported(set, version);
    },
    run(batch) {
      return Excel.run((context) => batch(context as unknown as ExcelContext));
    },
    async release(handles: EventHandle[]) {
      for (const handle of handles) {
        // An EventHandlerResult must be removed through the context that added it.
        const result = handle as unknown as { context: Excel.RequestContext; remove(): void };
        const run = Excel.run as unknown as (
          context: Excel.RequestContext,
          batch: (context: Excel.RequestContext) => Promise<void>,
        ) => Promise<void>;
        try {
          await run(result.context, async (context) => {
            result.remove();
            await context.sync();
          });
        } catch {
          // The sheet is gone, and its handlers with it.
        }
      }
    },
  };
}
