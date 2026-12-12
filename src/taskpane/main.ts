import { officeHost } from "../office/excel";
import { mountPane, type PaneEvents } from "./pane";

/** Office.js loads asynchronously. Wait for it, then for Office.onReady. */
function officeReady(): Promise<void> {
  return new Promise((resolve) => {
    const poll = (tries: number) => {
      if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
        void Office.onReady(() => resolve());
        return;
      }
      if (tries < 100) setTimeout(() => poll(tries + 1), 100);
    };
    poll(0);
  });
}

function inExcel(): boolean {
  return typeof Excel !== "undefined" && typeof Excel.run === "function";
}

async function listen(events: PaneEvents): Promise<void> {
  await officeReady();
  if (!inExcel()) throw new Error("Not running inside Excel.");
  await Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.onActivated.add(async () => events.activated());
    context.workbook.onSelectionChanged.add(async () => events.selection());
    sheets.onDeleted.add(async (event) => events.deleted(event.worksheetId));
    await context.sync();
  });
}

const app = document.getElementById("app");
if (app) mountPane(app, { host: () => (inExcel() ? officeHost() : null), listen });
