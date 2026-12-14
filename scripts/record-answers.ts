/**
 * Records the model's answer to each example prompt in the pane, exactly as returned, with the
 * model id the API reported. The pane replays these when the live model is off or out of budget.
 *
 *   set -a; . /path/to/.env; set +a; npm run record-answers
 *
 * Needs OPENUI_LLM_API_BASE, OPENUI_LLM_API_KEY and OPENUI_LLM_MODEL. Never prints the key.
 */
import { readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { openuiSystemPrompt } from "../src/library/openui";
import { EXAMPLES } from "../src/taskpane/examples";

const base = process.env.OPENUI_LLM_API_BASE?.replace(/\/$/, "") ?? "";
const key = process.env.OPENUI_LLM_API_KEY ?? "";
const model = process.env.OPENUI_LLM_MODEL ?? "";
if (!base || !key || !model) {
  console.error("Set OPENUI_LLM_API_BASE, OPENUI_LLM_API_KEY and OPENUI_LLM_MODEL.");
  process.exit(1);
}
const sheetPrompt = readFileSync(resolve("src/library/system-prompt.txt"), "utf8");
const only = process.argv[2];

for (const example of EXAMPLES) {
  if (only && example.id !== only) continue;
  if (example.data) continue; // Needs a selection on the sheet; there is nothing to record without one.
  for (const components of ["excel", "openui"] as const) {
    const system = components === "openui" ? openuiSystemPrompt() : sheetPrompt;
    const response = await fetch(`${base}/chat/completions`, {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${key}` },
      body: JSON.stringify({ model, stream: false, max_tokens: 4096, messages: [{ role: "system", content: system }, { role: "user", content: example.text }] }),
    });
    if (!response.ok) {
      console.error(`${example.id} ${components}: HTTP ${response.status}`);
      continue;
    }
    const body = (await response.json()) as { model?: string; choices?: { message?: { content?: string } }[] };
    const answer = body.choices?.[0]?.message?.content ?? "";
    const file = `demos/recorded/${example.id}-${components}.json`;
    const record = { request: example.text, components, model: body.model ?? model, recordedAt: new Date().toISOString(), answer };
    writeFileSync(file, `${JSON.stringify(record, null, 2)}\n`);
    console.log(`${file}: ${answer.length} chars from ${record.model}`);
  }
}
