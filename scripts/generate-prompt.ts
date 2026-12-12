import { writeFileSync } from "node:fs";
import { systemPrompt } from "../src/library/excel";

for (const [kind, file] of [
  ["fresh", "src/library/system-prompt.txt"],
  ["data", "src/library/system-prompt-data.txt"],
] as const) {
  const prompt = systemPrompt(kind);
  writeFileSync(file, prompt);
  console.log(`wrote ${file} (${prompt.length} chars)`);
}
