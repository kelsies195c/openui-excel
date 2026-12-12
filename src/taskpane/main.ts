import saas from "../../demos/saas.oui?raw";
import sales from "../../demos/sales.oui?raw";
import budget from "../../demos/budget.oui?raw";
import budgetEdit from "../../demos/budget-edit.oui?raw";
import orders from "../../demos/orders.oui?raw";
import tour from "../../demos/tour.oui?raw";
import stamp from "../generated/conformance.json";
import { conformanceLabel } from "./conformance";
import prompt from "../library/system-prompt.txt?raw";
import { officeHost } from "../office/excel";
import { describeSelection, nextDashboardSheet, writeOrders } from "../office/workbook";
import type { ExcelHost } from "../office/types";
import { describeError } from "../office/apply";
import { selectionBrief } from "../runtime/range-shape";
import { createSession, type FrameInfo, type Session } from "../runtime/session";
import { replayGap } from "./replay";
import { followUpPrompt, healRequest, openExternal, programText, streamChat, type ChatMessage } from "./stream";
import "./pane.css";

const DEMOS: Record<string, string> = { saas, sales, budget, orders, tour };
const STORAGE = "openui-excel.settings";

interface Settings {
  /** When true, call a user-supplied endpoint. Otherwise POST /api/chat on this origin. */
  custom: boolean;
  baseUrl: string;
  model: string;
  apiKey: string;
}

const app = document.getElementById("app");
let session: Session | null = null;
let sessionKey = "";
let busy = false;
let frames: FrameInfo[] = [];

/** Timings of the last run, for anyone looking at the pane from devtools. */
declare global {
  interface Window {
    openuiRun?: { demo: string; ms: number; frames: FrameInfo[]; error?: string; changed?: string[]; errors?: string[] };
  }
}

function boot(): void {
  if (!app) return;
  app.innerHTML = "";
  const settings = loadSettings();

  const header = document.createElement("header");
  const title = document.createElement("h1");
  title.textContent = "OpenUI";
  const lead = document.createElement("p");
  lead.textContent = "The sheet is the interface. Play a demo, or describe one.";
  header.append(title, lead);

  const demos = document.createElement("div");
  demos.className = "demos";
  for (const [id, label] of [
    ["saas", "SaaS metrics"],
    ["sales", "Sales"],
    ["budget", "Budget"],
    ["orders", "Your data"],
    ["tour", "Spec tour"],
  ] as const) {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.addEventListener("click", () => void (id === "orders" ? playOrders() : play(id)));
    demos.append(button);
  }
  const edit = document.createElement("button");
  edit.type = "button";
  edit.textContent = "Edit";
  edit.addEventListener("click", () => void playEdit());
  demos.append(edit);

  const ask = document.createElement("label");
  ask.textContent = "What should the sheet show?";
  const box = document.createElement("textarea");
  box.placeholder = "A runway planner with headcount, spend, and cash.";
  ask.append(box);

  const draw = document.createElement("button");
  draw.type = "button";
  draw.className = "draw";
  draw.textContent = "Draw on the sheet";
  draw.addEventListener("click", () => void askModel(box.value));

  const fresh = document.createElement("button");
  fresh.type = "button";
  fresh.id = "fresh";
  fresh.className = "secondary";
  fresh.textContent = "Start over";
  fresh.title = "Forget the current program so the next prompt draws a new sheet instead of editing this one";
  fresh.addEventListener("click", () => {
    session = null;
    sessionKey = "";
    writeStream("");
    setStatus("Next prompt draws a new sheet.");
  });
  const row = document.createElement("div");
  row.className = "row";
  row.append(draw, fresh);

  const details = document.createElement("details");
  const summary = document.createElement("summary");
  summary.textContent = "Custom endpoint";
  const fields = document.createElement("div");
  fields.className = "settings";
  const custom = document.createElement("label");
  custom.className = "check";
  const useOwn = document.createElement("input");
  useOwn.type = "checkbox";
  useOwn.checked = settings.custom;
  custom.append(useOwn, document.createTextNode(" Use my own model"));
  const baseUrl = field("Base URL", settings.baseUrl, "text");
  const model = field("Model", settings.model, "text");
  const apiKey = field("API key", settings.apiKey, "password");
  fields.append(custom, baseUrl.label, model.label, apiKey.label);
  details.append(summary, fields);
  const persist = () => {
    saveSettings({
      custom: useOwn.checked,
      baseUrl: baseUrl.input.value,
      model: model.input.value,
      apiKey: apiKey.input.value,
    });
  };
  for (const input of [useOwn, baseUrl.input, model.input, apiKey.input]) input.addEventListener("change", persist);

  const status = document.createElement("p");
  status.id = "status";
  status.setAttribute("role", "status");

  const stream = document.createElement("pre");
  stream.id = "stream";
  stream.setAttribute("aria-label", "OpenUI program");
  const program = document.createElement("details");
  program.open = true;
  const programSummary = document.createElement("summary");
  programSummary.textContent = "Program";
  program.append(programSummary, stream);

  const footer = document.createElement("footer");
  footer.textContent = conformanceLabel(stamp);

  const caption = (text: string) => {
    const p = document.createElement("p");
    p.className = "caption";
    p.textContent = text;
    return p;
  };
  app.append(header, caption("Demos"), demos, caption("Ask the model"), ask, row, status, program, details, footer);
}

function field(name: string, value: string, type: string): { label: HTMLLabelElement; input: HTMLInputElement } {
  const label = document.createElement("label");
  label.textContent = name;
  const input = document.createElement("input");
  input.type = type;
  input.value = value;
  input.autocomplete = type === "password" ? "off" : "on";
  label.append(input);
  return { label, input };
}

function loadSettings(): Settings {
  const fallback: Settings = {
    custom: false,
    baseUrl: "https://api.openai.com/v1",
    model: "gpt-4o-mini",
    apiKey: "",
  };
  try {
    const raw = localStorage.getItem(STORAGE);
    if (!raw) return fallback;
    const parsed = JSON.parse(raw) as Partial<Settings>;
    return {
      custom: parsed.custom === true,
      baseUrl: parsed.baseUrl || fallback.baseUrl,
      model: parsed.model || fallback.model,
      apiKey: parsed.apiKey || "",
    };
  } catch {
    return fallback;
  }
}

function saveSettings(settings: Settings): void {
  localStorage.setItem(STORAGE, JSON.stringify(settings));
}

function setStatus(message: string, failed = false): void {
  const status = document.getElementById("status");
  if (!status) return;
  status.textContent = message;
  status.classList.toggle("error", failed);
}

function status0(): string {
  return `On the sheet, ${frames.length} frames.`;
}

function setBusy(value: boolean): void {
  busy = value;
  if (!app) return;
  app.querySelectorAll("button").forEach((button) => {
    button.disabled = value;
  });
}

function sheetStatus(live: Session, seconds: string, hint: string): string {
  const problems = live.errors().filter((error) => error.severity !== "warning");
  const detail = problems.map((error) => error.message || error.statementId || "error").join("; ");
  const base = `On the sheet in ${seconds} s, ${frames.length} frames.`;
  return detail ? `${base} ${detail}` : `${base} ${hint}`;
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
  let active = false;
  for (const line of text.split("\n")) {
    const match = /^(\$?[A-Za-z_][\w]*)\s*=/.exec(line);
    if (match) active = marked.has(match[1]);
    const span = document.createElement("span");
    if (active) span.className = "changed";
    span.textContent = `${line}\n`;
    stream.append(span);
  }
  stream.scrollTop = stream.scrollHeight;
}

function excelHost(): ExcelHost | null {
  if (typeof Excel === "undefined" || typeof Excel.run !== "function") return null;
  return officeHost();
}

function openSession(sheetName?: string): Session | null {
  const host = excelHost();
  if (!host) return null;
  const key = sheetName ?? "";
  if (session && sessionKey === key) return session;
  sessionKey = key;
  session = createSession(host, {
    sheetName,
    intervalMs: 250,
    onFrame(info) {
      frames.push(info);
    },
    onError(message) {
      setStatus(`Excel refused a frame: ${message}. Redrawing.`, true);
    },
    onAction(event) {
      if (event.type === "open_url" && event.params.url) openExternal(String(event.params.url));
      else if (event.type === "continue_conversation" && event.humanFriendlyMessage) void askModel(event.humanFriendlyMessage);
      else if (event.humanFriendlyMessage) setStatus(event.humanFriendlyMessage);
    },
  });
  return session;
}

async function play(name: string): Promise<void> {
  if (busy) return;
  const chunks = JSON.parse(DEMOS[name] ?? "[]") as string[];
  setBusy(true);
  writeStream("");
  const live = openSession();
  const started = Date.now();
  frames = [];
  try {
    if (!live) {
      writeStream(chunks.join(""));
      setStatus("Open this add-in in Excel to draw on the sheet.");
      return;
    }
    setStatus("Clearing the last render.");
    await live.begin();
    setStatus("Streaming onto the sheet.");
    let shown = "";
    for (let index = 0; index < chunks.length; index++) {
      shown += chunks[index];
      writeStream(shown);
      const last = index === chunks.length - 1;
      if (last) {
        setStatus("Finishing the sheet.");
        await live.push(chunks[index], true);
      } else {
        // Frames are throttled inside the session; the stream does not wait for Excel.
        void live.push(chunks[index], false);
        await new Promise((resolve) => setTimeout(resolve, replayGap(chunks.length)));
      }
    }
    await live.idle();
    const seconds = ((Date.now() - started) / 1000).toFixed(1);
    setStatus(sheetStatus(live, seconds, "Edit an input or pick from a dropdown."));
    window.openuiRun = { demo: name, ms: Date.now() - started, frames };
  } catch (error) {
    const message = describeError(error);
    window.openuiRun = { demo: name, ms: Date.now() - started, frames, error: message };
    setStatus(`Excel error: ${message}`, true);
  } finally {
    setBusy(false);
  }
}

async function playOrders(): Promise<void> {
  if (busy) return;
  const host = excelHost();
  if (!host) {
    setStatus("Open this add-in in Excel to draw on the sheet.");
    return;
  }
  setBusy(true);
  writeStream("");
  const started = Date.now();
  frames = [];
  try {
    setStatus("Writing sample orders to Data.");
    await writeOrders(host);
    const live = openSession(await nextDashboardSheet(host));
    if (!live) return;
    const chunks = JSON.parse(orders) as string[];
    setStatus("Streaming onto the sheet.");
    await live.begin();
    let shown = "";
    for (let index = 0; index < chunks.length; index++) {
      shown += chunks[index];
      writeStream(shown);
      const last = index === chunks.length - 1;
      if (last) {
        setStatus("Finishing the sheet.");
        await live.push(chunks[index], true);
      } else {
        void live.push(chunks[index], false);
        await new Promise((resolve) => setTimeout(resolve, replayGap(chunks.length)));
      }
    }
    await live.idle();
    const seconds = ((Date.now() - started) / 1000).toFixed(1);
    setStatus(`On the sheet in ${seconds} s, ${frames.length} frames. Edit a revenue cell on Data.`);
    window.openuiRun = { demo: "orders", ms: Date.now() - started, frames };
  } catch (error) {
    const message = describeError(error);
    window.openuiRun = { demo: "orders", ms: Date.now() - started, frames, error: message };
    setStatus(`Excel error: ${message}`, true);
  } finally {
    setBusy(false);
  }
}

/** Apply the recorded Budget edit without calling the model. Plays Budget first when that sheet is not up. */
async function playEdit(): Promise<void> {
  if (busy) return;
  if (!excelHost()) {
    setStatus("Open this add-in in Excel to draw on the sheet.");
    return;
  }
  if (!session?.program().includes('Sheet("Budget planner"')) await play("budget");
  const live = session;
  if (!live?.program().includes('Sheet("Budget planner"')) return;
  setBusy(true);
  frames = [];
  const started = Date.now();
  try {
    const changed = await live.applyPatch(budgetEdit);
    writeStream(live.program(), changed);
    const seconds = ((Date.now() - started) / 1000).toFixed(1);
    setStatus(changed.length ? `Changed ${changed.join(", ")} in ${seconds} s.` : `No statements changed (${seconds} s).`);
    window.openuiRun = { demo: "edit", ms: Date.now() - started, frames, changed };
  } catch (error) {
    const message = describeError(error);
    window.openuiRun = { demo: "edit", ms: Date.now() - started, frames, error: message };
    setStatus(`Excel error: ${message}`, true);
  } finally {
    setBusy(false);
  }
}

async function askModel(text: string): Promise<void> {
  if (busy) return;
  const request = text.trim();
  if (!request) {
    setStatus("Describe the sheet first.");
    return;
  }
  const settings = loadSettings();
  if (settings.custom && !settings.apiKey) {
    setStatus("Add an API key under Custom endpoint, or leave that option off.");
    return;
  }
  const host = excelHost();
  if (!host) {
    setStatus("Open this add-in in Excel to draw on the sheet.");
    return;
  }
  setBusy(true);
  writeStream("");
  let note = "";
  let live: Session | null;
  try {
    const brief = await describeSelection(host);
    if (brief) {
      note = selectionBrief(brief);
      live = openSession(await nextDashboardSheet(host));
    } else if (session?.program().trim()) {
      live = session;
    } else {
      live = openSession();
    }
  } catch (error) {
    setStatus(describeError(error), true);
    setBusy(false);
    return;
  }
  if (!live) {
    setBusy(false);
    return;
  }
  const followUp = !note && live.program().trim().length > 0;
  const messages: ChatMessage[] = [
    { role: "system", content: prompt },
    { role: "user", content: followUp ? followUpPrompt(request, live.program()) : note ? `${request}\n\n${note}` : request },
  ];
  const started = Date.now();
  frames = [];
  try {
    if (followUp) {
      setStatus("Editing the sheet.");
      const patch = await collectText(chatInput(settings, messages));
      const changed = await live.applyPatch(patch);
      await live.idle();
      writeStream(live.program(), changed);
      const seconds = ((Date.now() - started) / 1000).toFixed(1);
      setStatus(changed.length ? `Changed ${changed.join(", ")} in ${seconds} s.` : `No statements changed (${seconds} s).`);
      window.openuiRun = { demo: "model", ms: Date.now() - started, frames, changed };
      return;
    }
    setStatus("Streaming onto the sheet.");
    await live.begin();
    const program = await feedProgram(live, chatInput(settings, messages));
    const follow = healRequest(live.errors());
    if (follow) {
      setStatus("Fixing the program.");
      let patchRaw = "";
      const patch = await streamChat(
        chatInput(settings, [...messages, { role: "assistant", content: program }, { role: "user", content: follow }]),
        (delta) => {
          patchRaw += delta;
          writeStream(`${program}\n${programText(patchRaw, false)}`);
        },
      );
      const cleaned = programText(patch || patchRaw, true);
      const changed = await live.applyPatch(cleaned);
      writeStream(live.program(), changed);
    }
    await live.idle();
    const seconds = ((Date.now() - started) / 1000).toFixed(1);
    setStatus(`On the sheet in ${seconds} s, ${frames.length} frames.`);
    const issues = live.errors().map((error) => `${error.severity ?? "error"}: ${error.statementId ?? ""} ${error.message ?? ""}`);
    window.openuiRun = { demo: "model", ms: Date.now() - started, frames, errors: issues };
    if (issues.some((issue) => !issue.startsWith("warning"))) setStatus(`${status0()} Some statements have errors: ${issues.join("; ")}`);
  } catch (error) {
    const message = describeError(error);
    window.openuiRun = { demo: "model", ms: Date.now() - started, frames, error: message };
    setStatus(message, true);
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

/** Collect a patch. It is applied once, so unchanged objects are not redrawn statement by statement. */
async function collectText(input: ReturnType<typeof chatInput>): Promise<string> {
  let raw = "";
  await streamChat(input, async (delta) => {
    raw += delta;
    writeStream(programText(raw, false));
  });
  return programText(raw, true);
}

/** One statement at a time, even when the model sends the program in a burst. */
const STATEMENT_MS = 450;

/** Push cleaned Lang as it arrives. Fences and an unfinished think block never reach the sheet. */
async function feedProgram(live: Session, input: ReturnType<typeof chatInput>): Promise<string> {
  let raw = "";
  let sent = "";
  let pending = "";
  let last = 0;
  const release = async (piece: string, isLast: boolean) => {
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
    if (done) await release(pending, true);
  };
  await streamChat(input, async (delta) => {
    raw += delta;
    await drain(false);
  });
  await drain(true);
  return sent;
}

boot();
