export interface ChatMessage {
  role: "system" | "user" | "assistant";
  content: string;
}

export interface HealError {
  message?: string;
  hint?: string;
  statementId?: string;
  severity?: string;
}

/** One follow-up, and only when the parser left a message and a hint. */
export function healRequest(errors: HealError[]): string | null {
  const actionable = errors.filter((error) => error.severity !== "warning" && error.message && error.hint);
  if (actionable.length === 0) return null;
  const body = actionable.map((error) => ({
    message: error.message,
    hint: error.hint,
    statementId: error.statementId,
  }));
  return `The program has errors. Reply with only the OpenUI Lang statements that fix them.\n${JSON.stringify(body)}`;
}

export function takeEvents(buffer: string): { events: string[]; rest: string } {
  const parts = buffer.split(/\r?\n\r?\n/);
  const rest = parts.pop() ?? "";
  return { events: parts.filter((part) => part.trim().length > 0), rest };
}

/** One SSE event → the next piece of the program, or the end of the stream. */
export function deltaText(event: string): { text: string; done: boolean } {
  const data = event
    .split(/\r?\n/)
    .filter((line) => line.startsWith("data:"))
    .map((line) => line.slice(5).trim())
    .join("");
  if (!data) return { text: "", done: false };
  if (data === "[DONE]") return { text: "", done: true };
  try {
    const parsed = JSON.parse(data) as { choices?: { delta?: { content?: string | null } }[] };
    return { text: parsed.choices?.[0]?.delta?.content ?? "", done: false };
  } catch {
    return { text: "", done: false };
  }
}

/** Read an OpenAI-style event stream. No network of its own. */
export async function readSse(body: ReadableStream<Uint8Array>, onDelta: (text: string) => void): Promise<string> {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  let pending = "";
  let program = "";
  for (;;) {
    const { value, done } = await reader.read();
    pending += decoder.decode(value, { stream: !done });
    const taken = takeEvents(pending);
    pending = taken.rest;
    for (const event of taken.events) {
      const delta = deltaText(event);
      if (delta.done) return program;
      if (!delta.text) continue;
      program += delta.text;
      onDelta(delta.text);
    }
    if (done) break;
  }
  const tail = deltaText(pending);
  if (tail.text) {
    program += tail.text;
    onDelta(tail.text);
  }
  return program;
}

export async function streamChat(
  input: { url: string; apiKey: string; model: string; messages: ChatMessage[] },
  onDelta: (text: string) => void,
  fetchImpl: typeof fetch = fetch,
): Promise<string> {
  const response = await fetchImpl(input.url, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${input.apiKey}`,
    },
    body: JSON.stringify({ model: input.model, stream: true, messages: input.messages }),
  });
  if (!response.ok || !response.body) {
    throw new Error(`The model request failed (${response.status}).`);
  }
  return readSse(response.body, onDelta);
}
