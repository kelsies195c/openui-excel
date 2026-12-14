import saas from "../../demos/saas.oui?raw";
import sales from "../../demos/sales.oui?raw";
import budget from "../../demos/budget.oui?raw";
import budgetEdit from "../../demos/budget-edit.oui?raw";
import orders from "../../demos/orders.oui?raw";
import tour from "../../demos/tour.oui?raw";
import links from "../../demos/links.oui?raw";
import openuiTour from "../../demos/openui-tour.oui?raw";
import { openuiSystemPrompt } from "../library/openui";
import { excelRenderer, openuiRenderer, type RendererLibrary } from "../library/renderers";
import stamp from "../generated/conformance.json";
import { conformanceLabel } from "./conformance";
import freshPrompt from "../library/system-prompt.txt?raw";
import dataPrompt from "../library/system-prompt-data.txt?raw";
import { describeRange, describeSelection, retarget, writeOrders } from "../office/workbook";
import { createOwnedSheet, ownedSheets, type OwnedSheet } from "../office/registry";
import type { ExcelHost } from "../office/types";
import { describeError, showTop } from "../office/apply";
import { selectionBrief } from "../runtime/range-shape";
import { createSession, type FrameInfo, type Session } from "../runtime/session";
import { replayGap } from "./replay";
import {
  assistantPrompt,
  followUpPrompt,
  friendlyError,
  healRequest,
  ModelError,
  openExternal,
  programText,
  splitReply,
  quota,
  streamChat,
  type ChatMessage,
} from "./stream";
import "./pane.css";
import { EXAMPLES } from "./examples";
import loanExcel from "../../demos/recorded/loan-excel.json";
import loanOpenui from "../../demos/recorded/loan-openui.json";
import inventoryExcel from "../../demos/recorded/inventory-excel.json";
import inventoryOpenui from "../../demos/recorded/inventory-openui.json";
import readingExcel from "../../demos/recorded/reading-excel.json";
import readingOpenui from "../../demos/recorded/reading-openui.json";

const DEMOS: Record<string, string> = { saas, sales, budget, orders, tour, links, openui: openuiTour };

/** Model answers to the example prompts, recorded by scripts/record-answers.ts, keyed `<example>-<components>`. */
const RECORDED: Record<string, { request: string; model: string; answer: string }> = {
  "loan-excel": loanExcel,
  "loan-openui": loanOpenui,
  "inventory-excel": inventoryExcel,
  "inventory-openui": inventoryOpenui,
  "reading-excel": readingExcel,
  "reading-openui": readingOpenui,
};
for (const [id, record] of Object.entries(RECORDED)) {
  // Replayed one line at a time, as the live path releases statements.
  DEMOS[`recorded:${id}`] = JSON.stringify(programText(record.answer, true).split(/(?<=\n)/));
}

/** The recorded answer for what is in the prompt box, if it is an example prompt. */
function recordedFor(request: string, components: Components): string | null {
  const example = EXAMPLES.find((item) => item.text === request.trim());
  const id = example && `${example.id}-${components}`;
  return id && RECORDED[id] ? `recorded:${id}` : null;
}

/** What the demo server said is left, after a call through it. */
function quotaLine(): string {
  if (quota.live !== "on") return "";
  const parts = [quota.hour != null ? `${quota.hour} left this hour` : "", quota.day != null ? `${quota.day} left today` : ""].filter(Boolean);
  return parts.length ? `Live model: ${parts.join(", ")}.` : "";
}

/** Which components the model writes with: the add-in's 14, or the OpenUI default library's 82 with upstream's prompt. */
type Components = "excel" | "openui";

/** A program written with the default library has `root = Stack(...)`; the add-in's own has `root = Sheet(...)`. */
function componentsOf(program: string): Components {
  return /^\s*root\s*=\s*Stack\(/m.test(program) ? "openui" : "excel";
}

function rendererFor(components: Components): RendererLibrary {
  return components === "openui" ? openuiRenderer : excelRenderer;
}
const STORAGE = "openui-excel.settings";

interface Settings {
  /** When true, call a user-supplied endpoint. Otherwise POST /api/chat on this origin. */
  custom: boolean;
  baseUrl: string;
  model: string;
  apiKey: string;
  /** The component set new sheets are written with. */
  components?: Components;
}

type Mode = "new" | "edit";
type Tone = "info" | "busy" | "ok" | "warn" | "error";

interface ActiveSheet {
  id: string;
  name: string;
  owned: OwnedSheet | null;
}



/** Workbook events the pane follows. */
export interface PaneEvents {
  /** Another sheet became the active one. */
  activated(): void;
  /** The selection moved. */
  selection(): void;
  /** A sheet was deleted. */
  deleted(id: string): void;
}

/**
 * Where the pane runs. In Excel the host is Excel.run and the events are Office's. The browser
 * playground passes the in-memory workbook instead; everything else in the pane is the same code.
 */
export interface PaneEnv {
  /** The workbook to draw on, or null when there is none (the pane opened outside Excel). */
  host(): ExcelHost | null;
  /** Subscribe to workbook events. Resolves once they are wired. */
  listen(events: PaneEvents): Promise<void>;
  /** Open a link from an @OpenUrl button. Defaults to Office's openBrowserWindow, then window.open. */
  openUrl?(url: string): void;
}

let app: HTMLElement | null = null;
let env: PaneEnv = { host: () => null, listen: async () => undefined };
/** One session per owned sheet. A replaced or deleted sheet's session is disposed. */
const sessions = new Map<string, Session>();
let busy = false;
/** The multi-cell selection on a sheet OpenUI did not draw, if any. */
let selected: string | null = null;
let frames: FrameInfo[] = [];
let mode: Mode = "new";
let active: ActiveSheet | null = null;

/** Timings of the last run, for anyone looking at the pane from devtools. */
declare global {
  interface Window {
    openuiRun?: {
      demo: string;
      ms: number;
      frames: FrameInfo[];
      error?: string;
      changed?: string[];
      errors?: string[];
      warnings?: string[];
      sheet?: string;
      reply?: string;
    };
    openuiSessions?: () => { id: string; handlers: number; program: number }[];
  }
}

function el<K extends keyof HTMLElementTagNameMap>(tag: K, props: Partial<HTMLElementTagNameMap[K]> = {}, ...children: (Node | string)[]): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  Object.assign(node, props);
  node.append(...children);
  return node;
}

function boot(): void {
  if (!app) return;
  app.innerHTML = "";
  const settings = loadSettings();

  const header = el("header", {}, el("h1", { textContent: "OpenUI" }), el("p", { textContent: "The sheet is the interface. Describe one, or play a demo." }));

  const tabs = el("nav", { className: "tabs" });
  for (const [id, label] of [["create", "Create"], ["program", "Program"]] as const) {
    const tab = el("button", { type: "button", className: "tab", textContent: label });
    tab.dataset.tab = id;
    tab.setAttribute("role", "tab");
    tab.addEventListener("click", () => showTab(id));
    tabs.append(tab);
  }

  const status = el("div", { id: "status" });
  status.setAttribute("role", "status");
  const reply = el("div", { id: "reply", hidden: true });

  // Create tab
  const target = el("div", { className: "target" });
  const seg = el("div", { className: "seg" });
  const modeNew = el("button", { type: "button", id: "mode-new", textContent: "New sheet" });
  const modeEdit = el("button", { type: "button", id: "mode-edit", textContent: "Edit this sheet" });
  modeNew.addEventListener("click", () => setMode("new"));
  modeEdit.addEventListener("click", () => setMode("edit"));
  seg.append(modeNew, modeEdit);
  target.append(seg, el("p", { id: "target-note" }));

  const box = el("textarea", { id: "prompt", placeholder: "A loan calculator with amount, rate and years." });
  const ask = el("label", { textContent: "What should the sheet show?" }, box);
  const chips = el("div", { className: "chips" });
  for (const { label, text } of EXAMPLES) {
    const chip = el("button", { type: "button", className: "chip", textContent: label });
    chip.addEventListener("click", () => {
      box.value = text;
      if (mode === "edit") setMode("new");
      box.focus();
    });
    chips.append(chip);
  }
  const pick = el("select", { id: "components" });
  pick.append(
    el("option", { value: "excel", textContent: "Sheet components (14)" }),
    el("option", { value: "openui", textContent: "OpenUI default library (82)" }),
  );
  pick.value = settings.components ?? "excel";
  pick.addEventListener("change", () => saveSettings({ ...loadSettings(), components: pick.value as Components }));
  const components = el("label", { className: "components", textContent: "Components " }, pick);
  const draw = el("button", { type: "button", className: "draw", textContent: "Draw on the sheet" });
  draw.addEventListener("click", () => void askModel(box.value));

  const demos = el("div", { className: "demos" });
  for (const [id, label] of [
    ["saas", "SaaS metrics"],
    ["sales", "Sales"],
    ["budget", "Budget"],
    ["orders", "Your data"],
    ["tour", "Spec tour"],
    ["links", "Links & ask"],
    ["openui", "OpenUI library"],
  ] as const) {
    const button = el("button", { type: "button", textContent: label });
    button.dataset.demo = id;
    button.addEventListener("click", () => void play(id));
    demos.append(button);
  }
  const edit = el("button", { type: "button", textContent: "Budget edit" });
  edit.dataset.demo = "edit";
  edit.title = "Apply a recorded follow-up to the Budget sheet, without the model";
  edit.addEventListener("click", () => void playEdit());
  demos.append(edit);

  const fields = el("div", { className: "settings" });
  const useOwn = el("input", { type: "checkbox", checked: settings.custom });
  const custom = el("label", { className: "check" }, useOwn, " Use my own model");
  const baseUrl = field("Base URL", settings.baseUrl, "text");
  const model = field("Model", settings.model, "text");
  const apiKey = field("API key", settings.apiKey, "password");
  fields.append(custom, baseUrl.label, model.label, apiKey.label);
  const details = el("details", {}, el("summary", { textContent: "Custom endpoint" }), fields);
  const persist = () => {
    saveSettings({ ...loadSettings(), custom: useOwn.checked, baseUrl: baseUrl.input.value, model: model.input.value, apiKey: apiKey.input.value });
  };
  for (const input of [useOwn, baseUrl.input, model.input, apiKey.input]) input.addEventListener("change", persist);

  const create = el(
    "section",
    { id: "tab-create", className: "panel" },
    target,
    ask,
    chips,
    components,
    draw,
    el("p", { className: "caption", textContent: "Demos (no model needed)" }),
    demos,
    details,
  );

  // Program tab
  const stream = el("pre", { id: "stream" });
  stream.setAttribute("aria-label", "OpenUI program");
  const program = el("section", { id: "tab-program", className: "panel", hidden: true }, stream);

  const footer = el("footer", { textContent: conformanceLabel(stamp) });
  app.append(header, tabs, status, reply, create, program, footer);
  showTab("create");
  renderTarget();
  setStatus("Pick an example or a demo. Every drawing goes on its own new sheet.", "info");
}

function showTab(id: "create" | "program"): void {
  document.getElementById("tab-create")!.hidden = id !== "create";
  document.getElementById("tab-program")!.hidden = id !== "program";
  document.querySelectorAll<HTMLButtonElement>(".tab").forEach((tab) => {
    const on = tab.dataset.tab === id;
    tab.classList.toggle("active", on);
    tab.setAttribute("aria-selected", String(on));
  });
}

function field(name: string, value: string, type: string): { label: HTMLLabelElement; input: HTMLInputElement } {
  const input = el("input", { type, value, autocomplete: type === "password" ? "off" : "on" });
  return { label: el("label", { textContent: name }, input), input };
}

function loadSettings(): Settings {
  const fallback: Settings = { custom: false, baseUrl: "https://api.openai.com/v1", model: "gpt-4o-mini", apiKey: "" };
  try {
    const raw = localStorage.getItem(STORAGE);
    if (!raw) return fallback;
    const parsed = JSON.parse(raw) as Partial<Settings>;
    return {
      custom: parsed.custom === true,
      baseUrl: parsed.baseUrl || fallback.baseUrl,
      model: parsed.model || fallback.model,
      apiKey: parsed.apiKey || "",
      components: parsed.components === "openui" ? "openui" : "excel",
    };
  } catch {
    return fallback;
  }
}

function saveSettings(settings: Settings): void {
  localStorage.setItem(STORAGE, JSON.stringify(settings));
}

function setStatus(message: string, tone: Tone = "info", title = ""): void {
  const status = document.getElementById("status");
  if (!status) return;
  status.className = tone;
  status.replaceChildren();
  if (title) status.append(el("strong", { textContent: title }), " ");
  status.append(message);
}

function showError(error: unknown, context = ""): void {
  if (error instanceof ModelError) {
    const friendly = friendlyError(error);
    setStatus(friendly.detail, "error", friendly.title);
    return;
  }
  setStatus(describeError(error), "error", context || "Something went wrong.");
}

function showReply(question: string, answer: string, pending = false): void {
  const reply = document.getElementById("reply");
  if (!reply) return;
  reply.hidden = false;
  reply.classList.toggle("pending", pending);
  reply.replaceChildren(
    el("p", { className: "q", textContent: question }),
    el("p", { className: "a", textContent: answer || (pending ? "Thinking…" : "") }),
  );
}

function setBusy(value: boolean): void {
  busy = value;
  if (!app) return;
  app.querySelectorAll<HTMLButtonElement>("button:not(.tab)").forEach((button) => {
    button.disabled = value;
  });
  if (!value) renderTarget();
}

function setMode(next: Mode): void {
  mode = next;
  renderTarget();
}

/** Show where the next prompt goes: a new sheet, or the active owned sheet in place. */
function renderTarget(): void {
  const editable = !!active?.owned && active.owned.kind === "ui" && (sessions.has(active.id) || !!active.owned.program);
  if (!editable && mode === "edit") mode = "new";
  const modeNew = document.getElementById("mode-new") as HTMLButtonElement | null;
  const modeEdit = document.getElementById("mode-edit") as HTMLButtonElement | null;
  const note = document.getElementById("target-note");
  if (!modeNew || !modeEdit || !note) return;
  modeNew.classList.toggle("on", mode === "new");
  modeEdit.classList.toggle("on", mode === "edit");
  modeEdit.disabled = busy || !editable;
  modeNew.disabled = busy;
  modeEdit.textContent = editable && active ? `Edit “${active.name}”` : "Edit this sheet";
  modeEdit.title = editable ? "The next prompt changes this sheet in place" : "Open a sheet OpenUI drew to edit it";
  note.textContent =
    mode === "edit" && active
      ? `The next prompt edits “${active.name}” in place. Only the statements it changes are redrawn.`
      : selected
        ? `The next prompt reads your selection ${selected} and draws on a new sheet. ${selected.split("!")[0]} is never written.`
        : "The next prompt draws a new OpenUI sheet. Select a range first to build on your own data. Your sheets are never written.";
}

function writeStream(text: string, changed: string[] = []): void {
  const stream = document.getElementById("stream");
  if (!stream) return;
  const marked = new Set(changed);
  if (marked.size === 0) {
    const last = [...text.matchAll(/^(\$?[A-Za-z_][\w]*)\s*=/gm)].at(-1)?.[1];
    if (last) marked.add(last);
  }
  stream.replaceChildren();
  let on = false;
  for (const line of text.split("\n")) {
    const match = /^(\$?[A-Za-z_][\w]*)\s*=/.exec(line);
    if (match) on = marked.has(match[1]);
    stream.append(el("span", { className: on ? "changed" : "", textContent: `${line}\n` }));
  }
  stream.scrollTop = stream.scrollHeight;
}

function excelHost(): ExcelHost | null {
  return env.host();
}

/** The session for an owned sheet. An older session for that sheet is disposed first. */
function openSession(host: ExcelHost, id: string, components: Components = "excel"): Session {
  const old = sessions.get(id);
  if (old) void old.dispose();
  const live = createSession(host, {
    sheetId: id,
    library: rendererFor(components),
    intervalMs: 250,
    onFrame(info) {
      frames.push(info);
    },
    onError(message) {
      setStatus(message, "error", "Excel refused a change.");
    },
    onRecovered(message) {
      setStatus(`Excel refused one change (${message}), so the sheet was drawn again from the start.`, "warn");
    },
    onAction(event) {
      if (event.type === "open_url" && event.params.url) {
        (env.openUrl ?? openExternal)(String(event.params.url));
        setStatus(`Opened ${String(event.params.url)}`, "ok");
      } else if (event.type === "continue_conversation") {
        const message = event.humanFriendlyMessage || "Tell me about this sheet.";
        void askAssistant(message, id, event.formState ?? {});
      } else if (event.humanFriendlyMessage) setStatus(event.humanFriendlyMessage, "info");
    },
  });
  sessions.set(id, live);
  return live;
}

async function dropSession(id: string): Promise<void> {
  const live = sessions.get(id);
  sessions.delete(id);
  await live?.dispose();
}

async function refreshActive(): Promise<void> {
  const host = excelHost();
  if (!host) return;
  // Only sessions that existed before the registry read can be stale: one opened meanwhile
  // belongs to a sheet that read may not have seen yet.
  const known = [...sessions.keys()];
  try {
    const sheet = await host.run(async (context) => {
      const current = context.workbook.worksheets.getActiveWorksheet();
      current.load("id,name");
      const range = context.workbook.getSelectedRange();
      range.load("address,rowCount,columnCount");
      await context.sync();
      return { id: current.id, name: current.name, address: range.address, cells: range.rowCount * range.columnCount };
    });
    const registry = await ownedSheets(host);
    const owned = registry.find((entry) => entry.id === sheet.id) ?? null;
    active = { id: sheet.id, name: sheet.name, owned };
    // A range on one of the person's sheets or on the sample orders: the next new-sheet prompt reads it.
    selected = (!owned || owned.kind === "data") && sheet.cells > 1 ? sheet.address : null;
    for (const id of known) {
      // A session whose sheet is gone has nothing to listen to.
      if (!registry.some((entry) => entry.id === id)) await dropSession(id);
    }
  } catch {
    active = null;
  }
  renderTarget();
}

/** A reloaded pane has no session for a sheet it drew earlier. Draw it again from the saved program. */
async function reconnect(): Promise<void> {
  const host = excelHost();
  if (!host || busy || !active?.owned || active.owned.kind !== "ui" || !active.owned.program) return;
  if (sessions.has(active.id)) return;
  const sheet = active;
  setBusy(true);
  try {
    setStatus(`Reconnecting “${sheet.name}” so its buttons and inputs work again.`, "busy");
    const live = openSession(host, sheet.id, componentsOf(sheet.owned!.program));
    await live.attach(sheet.owned!.program);
    await live.idle();
    writeStream(live.program());
    setStatus(`“${sheet.name}” is live again.`, "ok");
  } catch (error) {
    showError(error);
  } finally {
    setBusy(false);
  }
}

/** Stream recorded chunks onto a session at about model speed. */
async function streamChunks(live: Session, chunks: string[]): Promise<void> {
  let shown = "";
  for (let index = 0; index < chunks.length; index++) {
    shown += chunks[index];
    writeStream(shown);
    const last = index === chunks.length - 1;
    if (last) {
      await live.push(chunks[index], true);
    } else {
      // Frames are throttled inside the session; the stream does not wait for Excel.
      void live.push(chunks[index], false);
      await new Promise((resolve) => setTimeout(resolve, replayGap(chunks.length)));
    }
  }
}

/** After a draw: settle, scroll to A1, and say what happened, including any problems. */
async function finish(host: ExcelHost, live: Session, started: number, demo: string, hint: string, changed?: string[]): Promise<void> {
  await live.idle();
  const target = live.target();
  if (target) await showTop(host, target.id).catch(() => undefined);
  const seconds = ((Date.now() - started) / 1000).toFixed(1);
  const problems = live.errors().filter((error) => error.severity !== "warning");
  const warnings = live.warnings();
  const where = target ? `“${target.name}”` : "the sheet";
  const what = changed ? (changed.length ? `Changed ${changed.join(", ")} on ${where}` : `No statements changed on ${where}`) : `Drew ${where}`;
  if (problems.length) {
    const detail = problems.map((error) => `${error.statementId ? `${error.statementId}: ` : ""}${error.message ?? "error"}`).join("; ");
    setStatus(`${what} in ${seconds} s, but some statements could not be drawn: ${detail}`, "warn");
  } else if (warnings.length) {
    setStatus(`${what} in ${seconds} s. ${warnings.join(" ")}`, "warn", "Check the data fields.");
  } else {
    setStatus(`${what} in ${seconds} s. ${hint}`, "ok");
  }
  window.openuiRun = {
    demo,
    ms: Date.now() - started,
    frames,
    changed,
    sheet: target?.name,
    errors: problems.map((error) => `${error.statementId ?? ""} ${error.message ?? ""}`),
    warnings,
  };
  await refreshActive();
}

async function play(name: string): Promise<void> {
  if (busy) return;
  const host = excelHost();
  let chunks = JSON.parse(DEMOS[name] ?? "[]") as string[];
  if (!host) {
    writeStream(chunks.join(""));
    showTab("program");
    setStatus("Open this add-in in Excel to draw on the sheet.", "warn");
    return;
  }
  setBusy(true);
  showTab("program");
  writeStream("");
  const started = Date.now();
  frames = [];
  try {
    if (name === "orders") {
      setStatus("Writing sample orders to a Data sheet.", "busy");
      chunks = retarget(chunks, await writeOrders(host));
    }
    setStatus("Making a new sheet.", "busy");
    const sheet = await createOwnedSheet(host);
    const live = openSession(host, sheet.id, componentsOf(chunks.join("")));
    setStatus(`Streaming onto “${sheet.name}”.`, "busy");
    await live.begin();
    await streamChunks(live, chunks);
    const hints: Record<string, string> = {
      orders: "Edit a revenue cell on the Data sheet and the dashboard follows.",
      links: "Click a button cell. “What should I do next?” asks the model.",
      tour: "One statement is broken on purpose; the rest still renders.",
      openui: "All 82 default components as Excel objects. Tick a checkbox, pick a tab, open the dialog.",
      ...Object.fromEntries(Object.entries(RECORDED).map(([id, record]) => [`recorded:${id}`, `Recorded answer from ${record.model}, replayed exactly as it was returned.`])),
    };
    await finish(host, live, started, name, hints[name] ?? "Edit an input or pick from a dropdown.");
  } catch (error) {
    window.openuiRun = { demo: name, ms: Date.now() - started, frames, error: describeError(error) };
    showError(error);
  } finally {
    setBusy(false);
  }
}

/** Apply the recorded Budget edit without calling the model. Plays Budget first when that sheet is not up. */
async function playEdit(): Promise<void> {
  if (busy) return;
  const host = excelHost();
  if (!host) {
    setStatus("Open this add-in in Excel to draw on the sheet.", "warn");
    return;
  }
  const isBudget = (id?: string) => !!id && !!sessions.get(id)?.program().includes('Sheet("Budget planner"');
  if (!isBudget(active?.id)) {
    await play("budget");
    await refreshActive();
  }
  const id = active?.id;
  const live = id ? sessions.get(id) : undefined;
  if (!live || !isBudget(id)) return;
  setBusy(true);
  showTab("program");
  frames = [];
  const started = Date.now();
  try {
    const changed = await live.applyPatch(budgetEdit);
    writeStream(live.program(), changed);
    await finish(host, live, started, "edit", "Try the new Add one and Save buttons.", changed);
  } catch (error) {
    window.openuiRun = { demo: "edit", ms: Date.now() - started, frames, error: describeError(error) };
    showError(error);
  } finally {
    setBusy(false);
  }
}

function chatInput(settings: Settings, messages: ChatMessage[]) {
  if (!settings.custom) return { url: "/api/chat", messages };
  const base = settings.baseUrl.replace(/\/$/, "");
  const url = base.endsWith("/chat/completions") ? base : `${base}/chat/completions`;
  return { url, apiKey: settings.apiKey, model: settings.model, messages };
}

/** The data briefs for every range a program reads, so an edit knows the columns and categories. */
async function dataBriefs(host: ExcelHost, program: string): Promise<string[]> {
  const addresses = [...program.matchAll(/Query\(\s*"read_range"\s*,\s*\{\s*address:\s*"([^"]+)"/g)].map((match) => match[1]);
  const briefs: string[] = [];
  for (const address of [...new Set(addresses)]) {
    const brief = await describeRange(host, address).catch(() => null);
    if (brief) briefs.push(`The program reads ${address}.\n${selectionBrief(brief)}`);
  }
  return briefs;
}

function systemFor(program: string): string {
  if (componentsOf(program) === "openui") return openuiSystemPrompt();
  return /"read_range"/.test(program) ? dataPrompt : freshPrompt;
}

async function askModel(text: string): Promise<void> {
  if (busy) return;
  const request = text.trim();
  if (!request) {
    setStatus("Describe the sheet first, or pick an example.", "warn");
    return;
  }
  const settings = loadSettings();
  if (settings.custom && !settings.apiKey) {
    setStatus("Add an API key under Custom endpoint, or leave that option off.", "warn");
    return;
  }
  const host = excelHost();
  if (!host) {
    setStatus("Open this add-in in Excel to draw on the sheet.", "warn");
    return;
  }
  setBusy(true);
  frames = [];
  const started = Date.now();
  try {
    await refreshActive();
    const brief = await describeSelection(host);
    const editing = !brief && mode === "edit" && !!active?.owned && active.owned.kind === "ui";
    if (editing) await editSheet(host, settings, request, started);
    else await drawNew(host, settings, request, brief ? selectionBrief(brief) : "", started);
  } catch (error) {
    window.openuiRun = { demo: "model", ms: Date.now() - started, frames, error: describeError(error) };
    showError(error, "The sheet could not be drawn.");
    const recorded = !settings.custom && error instanceof ModelError && (error.status === 503 || error.status === 429) ? recordedFor(request, settings.components ?? "excel") : null;
    if (recorded) offerRecorded(recorded);
    return;
  } finally {
    setBusy(false);
  }
  const left = quotaLine();
  if (left) document.getElementById("status")?.append(" ", left);
}

/** A button in the status line that replays the recorded answer to the prompt that could not be sent. */
function offerRecorded(name: string): void {
  const button = el("button", { type: "button", className: "recorded", textContent: "Play the recorded answer" });
  button.dataset.demo = name;
  button.addEventListener("click", () => void play(name));
  document.getElementById("status")?.append(" ", button);
}

/** A new sheet. It is made only once the model has sent the first piece of a program. */
async function drawNew(host: ExcelHost, settings: Settings, request: string, note: string, started: number): Promise<void> {
  // The default library has no data tools, so a selection brief always uses the add-in's components.
  const components: Components = note ? "excel" : (settings.components ?? "excel");
  const messages: ChatMessage[] = [
    { role: "system", content: note ? dataPrompt : components === "openui" ? openuiSystemPrompt() : freshPrompt },
    { role: "user", content: note ? `${request}\n\n${note}` : request },
  ];
  showTab("program");
  writeStream("");
  setStatus(note ? "Asking the model to build on your selection." : "Asking the model.", "busy");
  let live: Session | null = null;
  const ready = async (): Promise<Session> => {
    if (live) return live;
    const sheet = await createOwnedSheet(host);
    const session = openSession(host, sheet.id, components);
    live = session;
    setStatus(`Streaming onto “${sheet.name}”.`, "busy");
    await session.begin();
    return session;
  };
  const program = await feedProgram(ready, chatInput(settings, messages));
  const drawn = live as Session | null;
  if (!drawn) {
    setStatus("The model answered without a program. Try saying what the sheet should show.", "warn", "Nothing was drawn.");
    return;
  }
  await heal(drawn, settings, messages, program);
  await finish(host, drawn, started, "model", note ? "Edit the source cells and the dashboard follows." : "Edit an input, or switch to Edit to change it.");
}

/** A follow-up on the active owned sheet. The sheet changes only after the whole patch arrives. */
async function editSheet(host: ExcelHost, settings: Settings, request: string, started: number): Promise<void> {
  const sheet = active!;
  let live = sessions.get(sheet.id);
  if (!live || !live.program().trim()) {
    const saved = sheet.owned?.program ?? "";
    if (!saved.trim()) throw new Error(`“${sheet.name}” has no saved program. Switch to New sheet.`);
    live = openSession(host, sheet.id, componentsOf(saved));
    setStatus(`Reconnecting “${sheet.name}”.`, "busy");
    await live.attach(saved);
  }
  const program = live.program();
  const messages: ChatMessage[] = [
    { role: "system", content: systemFor(program) },
    { role: "user", content: followUpPrompt(request, program, await dataBriefs(host, program)) },
  ];
  showTab("program");
  setStatus(`Asking the model to edit “${sheet.name}”.`, "busy");
  const patch = await collectText(chatInput(settings, messages));
  if (!patch.trim()) {
    setStatus("The model sent no change.", "warn");
    return;
  }
  const changed = await live.applyPatch(patch);
  writeStream(live.program(), changed);
  const healed = await heal(live, settings, messages, patch);
  await finish(host, live, started, "model", "Switch to New sheet for an unrelated prompt.", [...new Set([...changed, ...healed])]);
}

/** One repair turn when the parser reports errors, on a first draw and on an edit alike. */
async function heal(live: Session, settings: Settings, messages: ChatMessage[], sent: string): Promise<string[]> {
  const follow = healRequest(live.errors());
  if (!follow) return [];
  setStatus("Fixing the program.", "busy");
  let raw = "";
  const before = live.program();
  await streamChat(
    chatInput(settings, [...messages, { role: "assistant", content: sent }, { role: "user", content: follow }]),
    (delta) => {
      raw += delta;
      writeStream(`${before}\n${programText(raw, false)}`);
    },
  );
  const changed = await live.applyPatch(programText(raw, true));
  writeStream(live.program(), changed);
  return changed;
}

/** A sheet button's @ToAssistant: the answer goes in the pane, and a patch, if any, onto that sheet. */
async function askAssistant(message: string, id: string, state: Record<string, unknown>): Promise<void> {
  const host = excelHost();
  const live = sessions.get(id);
  if (!host || !live) return;
  if (busy) {
    setStatus("Still drawing. Click the button again when the sheet is done.", "warn");
    return;
  }
  const settings = loadSettings();
  setBusy(true);
  const started = Date.now();
  frames = [];
  showReply(message, "", true);
  try {
    const program = live.program();
    const messages: ChatMessage[] = [
      { role: "system", content: systemFor(program) },
      { role: "user", content: assistantPrompt(message, program, state, await dataBriefs(host, program)) },
    ];
    setStatus("Asking the model.", "busy");
    let raw = "";
    await streamChat(chatInput(settings, messages), (delta) => {
      raw += delta;
      showReply(message, splitReply(raw).text, true);
    });
    const { text, patch } = splitReply(raw);
    showReply(message, text || "(The model changed the sheet without a comment.)");
    let changed: string[] = [];
    if (patch) {
      changed = await live.applyPatch(patch);
      writeStream(live.program(), changed);
    }
    const seconds = ((Date.now() - started) / 1000).toFixed(1);
    setStatus(changed.length ? `Answered and changed ${changed.join(", ")} in ${seconds} s.` : `Answered in ${seconds} s.`, "ok");
    window.openuiRun = { demo: "assistant", ms: Date.now() - started, frames, changed, reply: text };
  } catch (error) {
    showReply(message, "No answer.");
    window.openuiRun = { demo: "assistant", ms: Date.now() - started, frames, error: describeError(error) };
    showError(error);
  } finally {
    setBusy(false);
  }
}

/** Collect a patch. It is applied once, so unchanged objects are not redrawn statement by statement. */
async function collectText(input: ReturnType<typeof chatInput>): Promise<string> {
  let raw = "";
  await streamChat(input, async (delta) => {
    raw += delta;
    writeStream(programText(raw, false));
  });
  return programText(raw, true);
}

/** Pace between statements, so a burst from the model still builds up visibly. A 17-line program takes about 2 s. */
const STATEMENT_MS = 120;

/**
 * Push cleaned Lang as it arrives. Fences and an unfinished think block never reach the sheet.
 * `ready` makes the session when the first statement arrives, so a failed request draws nothing.
 */
async function feedProgram(ready: () => Promise<Session>, input: ReturnType<typeof chatInput>): Promise<string> {
  let raw = "";
  let sent = "";
  let pending = "";
  let last = 0;
  const release = async (piece: string, isLast: boolean) => {
    if (!piece.trim() && !isLast) return;
    const live = await ready();
    const wait = last ? STATEMENT_MS - (Date.now() - last) : 0;
    if (wait > 0) await new Promise((resolve) => setTimeout(resolve, wait));
    last = Date.now();
    if (isLast) await live.push(piece, true);
    else void live.push(piece, false);
  };
  const drain = async (done: boolean) => {
    const next = programText(raw, done);
    if (!next.startsWith(sent)) return;
    pending += next.slice(sent.length);
    sent = next;
    writeStream(sent);
    while (pending.includes("\n")) {
      const cut = pending.indexOf("\n");
      const line = pending.slice(0, cut + 1);
      pending = pending.slice(cut + 1);
      if (done && pending.length === 0) {
        await release(line, true);
        return;
      }
      await release(line, false);
    }
    if (done && sent.trim()) await release(pending, true);
  };
  await streamChat(input, async (delta) => {
    raw += delta;
    await drain(false);
  });
  await drain(true);
  return sent;
}

/** Workbook events: which sheet is active, what is selected, and which owned sheets were deleted. */
function listen(): void {
  window.openuiSessions = () =>
    [...sessions].map(([id, live]) => ({ id, handlers: live.handlerCount(), program: live.program().length }));
  void env
    .listen({
      activated: async () => {
        await refreshActive();
        await reconnect();
      },
      selection: () => void refreshActive(),
      deleted: async (id) => {
        await dropSession(id);
        await refreshActive();
      },
    })
    .then(refreshActive)
    .then(reconnect)
    .catch(() => undefined);
}

/** Draw the pane into `root` and start following the workbook. */
export function mountPane(root: HTMLElement, paneEnv: PaneEnv): void {
  app = root;
  env = paneEnv;
  boot();
  listen();
}
