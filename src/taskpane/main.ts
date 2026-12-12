import saas from "../../demos/saas.oui?raw";
import sales from "../../demos/sales.oui?raw";
import budget from "../../demos/budget.oui?raw";
import prompt from "../library/system-prompt.txt?raw";
import { officeHost } from "../office/excel";
import type { ExcelHost } from "../office/types";
import { describeError } from "../office/apply";
import { createSession, type FrameInfo, type Session } from "../runtime/session";
import { healRequest, streamChat, type ChatMessage } from "./stream";
import "./pane.css";

const DEMOS: Record<string, string> = { saas, sales, budget };
/** Gap between recorded chunks, close to a model's pace. Frames are throttled separately. */
const CHUNK_MS = 180;
const STORAGE = "openui-excel.settings";

interface Settings {
  baseUrl: string;
  model: string;
  apiKey: string;
}

const app = document.getElementById("app");
let session: Session | null = null;
let busy = false;
let frames: FrameInfo[] = [];

/** Timings of the last run, for anyone looking at the pane from devtools. */
declare global {
  interface Window {
    openuiRun?: { demo: string; ms: number; frames: FrameInfo[]; error?: string };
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
  ] as const) {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.addEventListener("click", () => void play(id));
    demos.append(button);
  }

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

  const details = document.createElement("details");
  const summary = document.createElement("summary");
  summary.textContent = "Endpoint";
  const fields = document.createElement("div");
  fields.className = "settings";
  const baseUrl = field("Base URL", settings.baseUrl, "text");
  const model = field("Model", settings.model, "text");
  const apiKey = field("API key", settings.apiKey, "password");
  fields.append(baseUrl.label, model.label, apiKey.label);
  details.append(summary, fields);
  for (const input of [baseUrl.input, model.input, apiKey.input]) {
    input.addEventListener("change", () => {
      saveSettings({ baseUrl: baseUrl.input.value, model: model.input.value, apiKey: apiKey.input.value });
    });
  }

  const status = document.createElement("p");
  status.id = "status";
  status.setAttribute("role", "status");

  const stream = document.createElement("pre");
  stream.id = "stream";
  stream.setAttribute("aria-label", "OpenUI program");

  app.append(header, demos, ask, draw, details, status, stream);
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
  const fallback = { baseUrl: "https://api.openai.com/v1", model: "gpt-4o-mini", apiKey: "" };
  try {
    const raw = localStorage.getItem(STORAGE);
    if (!raw) return fallback;
    const parsed = JSON.parse(raw) as Partial<Settings>;
    return {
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

function setBusy(value: boolean): void {
  busy = value;
  if (!app) return;
  app.querySelectorAll("button").forEach((button) => {
    button.disabled = value;
  });
}

function writeStream(text: string): void {
  const stream = document.getElementById("stream");
  if (!stream) return;
  stream.textContent = text;
  stream.scrollTop = stream.scrollHeight;
}

function excelHost(): ExcelHost | null {
  if (typeof Excel === "undefined" || typeof Excel.run !== "function") return null;
  return officeHost();
}

function sheet(): Session | null {
  const host = excelHost();
  if (!host) return null;
  session ??= createSession(host, {
    intervalMs: 250,
    onFrame(info) {
      frames.push(info);
    },
    onError(message) {
      setStatus(`Excel refused a frame: ${message}. Redrawing.`, true);
    },
    onAction(event) {
      if (event.type === "open_url" && event.params.url) window.open(String(event.params.url), "_blank", "noopener");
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
  const live = sheet();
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
        await new Promise((resolve) => setTimeout(resolve, CHUNK_MS));
      }
    }
    await live.idle();
    const seconds = ((Date.now() - started) / 1000).toFixed(1);
    setStatus(`On the sheet in ${seconds} s, ${frames.length} frames. Edit an input or pick from a dropdown.`);
    window.openuiRun = { demo: name, ms: Date.now() - started, frames };
  } catch (error) {
    const message = describeError(error);
    window.openuiRun = { demo: name, ms: Date.now() - started, frames, error: message };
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
  if (!settings.apiKey) {
    setStatus("Add an API key under Endpoint, or play a demo.");
    return;
  }
  const live = sheet();
  if (!live) {
    setStatus("Open this add-in in Excel to draw on the sheet.");
    return;
  }
  setBusy(true);
  writeStream("");
  const messages: ChatMessage[] = [
    { role: "system", content: prompt },
    { role: "user", content: request },
  ];
  try {
    setStatus("Streaming onto the sheet.");
    await live.begin();
    let shown = "";
    const program = await streamChat(chatInput(settings, messages), (delta) => {
      shown += delta;
      writeStream(shown);
      void live.push(delta, false);
    });
    await live.push("", true);
    const follow = healRequest(live.errors());
    if (follow) {
      setStatus("Fixing the program.");
      shown += "\n";
      const patch = await streamChat(
        chatInput(settings, [...messages, { role: "assistant", content: program }, { role: "user", content: follow }]),
        (delta) => {
          shown += delta;
          writeStream(shown);
        },
      );
      await live.applyPatch(patch);
    }
    await live.idle();
    setStatus("On the sheet.");
  } catch (error) {
    setStatus(describeError(error), true);
  } finally {
    setBusy(false);
  }
}

function chatInput(settings: Settings, messages: ChatMessage[]) {
  const base = settings.baseUrl.replace(/\/$/, "");
  const url = base.endsWith("/chat/completions") ? base : `${base}/chat/completions`;
  return { url, apiKey: settings.apiKey, model: settings.model, messages };
}

boot();
