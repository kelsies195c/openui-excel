import type { ExcelContext, ExcelHost } from "./types";

/** The real Excel.run host. Tests use the fake instead. */
export function officeHost(): ExcelHost {
  return {
    supports(set, version) {
      return Office.context.requirements.isSetSupported(set, version);
    },
    run(batch) {
      return Excel.run((context) => batch(context as unknown as ExcelContext));
    },
  };
}
