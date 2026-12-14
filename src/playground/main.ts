import { exportFake } from "../export/xlsx";
import { createFakeExcel } from "../office/fake-excel";
import { mountPane } from "../taskpane/pane";
import { mountGrid } from "./grid";
import "./playground.css";

/**
 * The browser playground: the add-in's own pane and session, drawing on the in-memory workbook the
 * tests use instead of Excel.run. The grid on the left is only a view of that workbook.
 */
const book = createFakeExcel();

const grid = document.getElementById("book");
const pane = document.getElementById("app");
if (grid && pane) {
  mountGrid(grid, book);
  mountPane(pane, {
    host: () => book,
    async listen(events) {
      // The workbook raises the same three events the pane subscribes to in Excel.
      book.on((event) => {
        if (event.type === "activated") events.activated();
        else if (event.type === "selection") events.selection();
        else events.deleted(event.id);
      });
    },
    openUrl(url) {
      window.open(url, "_blank", "noopener");
    },
  });
  document.getElementById("download")?.addEventListener("click", () => {
    // The same workbook the grid shows: every sheet, tables, charts, rules and formulas.
    const bytes = exportFake(book);
    const link = document.createElement("a");
    link.href = URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    link.download = `${book.active.replace(/[^\w -]+/g, "").trim() || "OpenUI"}.xlsx`;
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  });
  const demo = new URLSearchParams(location.search).get("demo");
  if (demo) document.querySelector<HTMLButtonElement>(`[data-demo="${CSS.escape(demo)}"]`)?.click();
}

declare global {
  interface Window {
    /** The in-memory workbook, for anyone checking the playground from devtools. */
    openuiBook?: typeof book;
  }
}
window.openuiBook = book;
