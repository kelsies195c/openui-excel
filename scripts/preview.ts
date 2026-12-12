import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { pathToFileURL } from "node:url";
import { resolve } from "node:path";
import { previewHtml } from "../src/render/preview-html";
import type { SheetSnapshot } from "../src/render/snapshot";
import { createSession } from "../src/runtime/session";
import { createFakeExcel } from "../src/office/fake-excel";

// Path to playwright/index.mjs; without it the preview writes HTML only.
const PLAYWRIGHT = process.env.PLAYWRIGHT_MODULE ?? "";

async function renderDemo(name: string): Promise<string> {
  const chunks = JSON.parse(readFileSync(resolve("demos", `${name}.oui`), "utf8")) as string[];
  const fake = createFakeExcel();
  const frames: SheetSnapshot[] = [];
  const session = createSession(fake, {
    intervalMs: Number(process.env.OPENUI_PREVIEW_MS ?? 200),
    onFrame: () => frames.push(structuredClone(fake.snapshot())),
  });
  await session.replay(chunks);
  mkdirSync("preview", { recursive: true });
  const file = resolve("preview", `${name}.html`);
  writeFileSync(file, previewHtml(name, frames));
  console.log(`${file} (${frames.length} frames)`);
  return file;
}

interface ShotPage {
  goto(url: string): Promise<unknown>;
  screenshot(options: { path: string; fullPage: boolean }): Promise<unknown>;
}

interface ShotBrowser {
  newPage(options: { viewport: { width: number; height: number } }): Promise<ShotPage>;
  close(): Promise<void>;
}

async function shoot(files: string[]): Promise<void> {
  if (!PLAYWRIGHT || !existsSync(PLAYWRIGHT)) {
    console.log(`playwright missing at ${PLAYWRIGHT}; HTML only`);
    return;
  }
  const loaded = (await import(PLAYWRIGHT)) as {
    chromium?: { launch(options: { headless: boolean; args: string[] }): Promise<ShotBrowser> };
    default?: { chromium?: { launch(options: { headless: boolean; args: string[] }): Promise<ShotBrowser> } };
  };
  const chromium = loaded.chromium ?? loaded.default?.chromium;
  if (!chromium) throw new Error("playwright did not export chromium");
  const browser = await chromium.launch({ headless: true, args: ["--mute-audio"] });
  try {
    const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
    for (const file of files) {
      await page.goto(pathToFileURL(file).href);
      const png = file.replace(/\.html$/, ".png");
      await page.screenshot({ path: png, fullPage: true });
      console.log(png);
    }
  } finally {
    await browser.close();
  }
}

const names = process.argv.slice(2);
const demos = names.length ? names : ["saas", "sales", "budget"];
const files: string[] = [];
for (const name of demos) files.push(await renderDemo(name));
await shoot(files);
