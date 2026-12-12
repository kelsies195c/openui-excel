import { writeFileSync } from "node:fs";
import { generateSystemPrompt } from "@openuidev/lang-core";
import { excelLibrary, excelPromptOptions } from "../src/library/excel";

const prompt = generateSystemPrompt({
  library: excelLibrary.toSpec(),
  promptOptions: excelPromptOptions,
});
writeFileSync("src/library/system-prompt.txt", prompt.endsWith("\n") ? prompt : `${prompt}\n`);
console.log(`wrote src/library/system-prompt.txt (${prompt.length} chars)`);
