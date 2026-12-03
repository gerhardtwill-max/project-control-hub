// Direct call from the add-in to the AI provider, using the firm's own key.
// No server of ours is involved.

const API_URL = "https://api.anthropic.com/v1/messages";

export const MODELS = [
  { id: "claude-sonnet-5-5", label: "Claude Sonnet 5.5 (recommended)" },
  { id: "claude-opus-5-5", label: "Claude Opus 5.5 (most thorough, slower)" },
  { id: "claude-haiku-5-5", label: "Claude Haiku 5.5 (fastest, lowest cost)" },
];

export class AIError extends Error {}

// Models that refuse a forced tool choice. Remembered for the session so the refusal costs one call only.
const NO_FORCED_TOOL = new Set();

function isToolChoiceRefusal(status, msg) {
  return status === 400 && /tool_choice/i.test(msg || "");
}

async function post(fetchImpl, apiKey, body) {
  let res;
  try {
    res = await fetchImpl(API_URL, {
      method: "POST",
      headers: {
        "content-type": "application/json",
        "x-api-key": apiKey,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true",
      },
      body: JSON.stringify(body),
    });
  } catch (e) {
    throw new AIError("Could not reach the AI service. Check the internet connection and try again.");
  }
  let data = null;
  try { data = await res.json(); } catch { /* fall through */ }
  return { res, data };
}

function toolInputFrom(data, tool) {
  const block = (data?.content || []).find((b) => b.type === "tool_use" && b.name === tool.name);
  if (block) return block.input;
  // Fallback: a JSON object written as text.
  const text = (data?.content || []).filter((b) => b.type === "text").map((b) => b.text).join("\n");
  const start = text.indexOf("{"), end = text.lastIndexOf("}");
  if (start >= 0 && end > start) {
    try { return JSON.parse(text.slice(start, end + 1)); } catch { /* not JSON */ }
  }
  return null;
}

/**
 * Ask the model to answer by filling in one tool, and return that tool's input.
 * Uses a forced tool choice where the model allows it; otherwise lets the model choose,
 * with an instruction that the tool must be used.
 */
export async function callTool({ apiKey, model, system, userContent, tool, maxTokens = 8000, fetchImpl = fetch }) {
  if (!apiKey) throw new AIError("No AI key is set. Add it in Settings.");
  const base = { model, max_tokens: maxTokens, tools: [tool], messages: [{ role: "user", content: userContent }] };
  const autoSystem = `${system}\n\nYou must give your answer by calling the ${tool.name} tool exactly once. Do not answer in plain text.`;

  let forced = !NO_FORCED_TOOL.has(model);
  let { res, data } = forced
    ? await post(fetchImpl, apiKey, { ...base, system, tool_choice: { type: "tool", name: tool.name } })
    : await post(fetchImpl, apiKey, { ...base, system: autoSystem, tool_choice: { type: "auto" } });

  if (forced && !res.ok && isToolChoiceRefusal(res.status, data?.error?.message)) {
    NO_FORCED_TOOL.add(model);
    forced = false;
    ({ res, data } = await post(fetchImpl, apiKey, { ...base, system: autoSystem, tool_choice: { type: "auto" } }));
  }

  if (!res.ok) {
    const msg = data?.error?.message || `status ${res.status}`;
    if (res.status === 401) throw new AIError("The AI key was rejected. Check it in Settings.");
    if (res.status === 429) throw new AIError("The AI service is busy or the account's limit was reached. Wait a minute and try again.");
    throw new AIError(`The AI service returned an error: ${msg}`);
  }
  if (data?.stop_reason === "max_tokens") throw new AIError("The AI's answer was cut off because it was too long. Try a shorter document, or split it.");
  const input = toolInputFrom(data, tool);
  if (!input) throw new AIError("The AI did not return a result in the expected form. Try again.");
  return input;
}

export async function testConnection({ apiKey, model, fetchImpl = fetch }) {
  const tool = { name: "ok", description: "Confirm", input_schema: { type: "object", properties: { ok: { type: "boolean" } }, required: ["ok"] } };
  const out = await callTool({ apiKey, model, system: "Reply using the tool.", userContent: "Confirm you can respond.", tool, maxTokens: 50, fetchImpl });
  return !!out.ok;
}
