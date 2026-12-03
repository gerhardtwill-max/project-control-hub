// Direct call from the add-in to the AI provider, using the firm's own key.
// No server of ours is involved.

const API_URL = "https://api.anthropic.com/v1/messages";

export const MODELS = [
  { id: "claude-sonnet-5-5", label: "Claude Sonnet 5.5 (recommended)" },
  { id: "claude-opus-5-5", label: "Claude Opus 5.5 (most thorough, slower)" },
  { id: "claude-haiku-5-5", label: "Claude Haiku 5.5 (fastest, lowest cost)" },
];

export class AIError extends Error {}

/**
 * Ask the model to answer by filling in one tool, and return that tool's input.
 */
export async function callTool({ apiKey, model, system, userContent, tool, maxTokens = 8000, fetchImpl = fetch }) {
  if (!apiKey) throw new AIError("No AI key is set. Add it in Settings.");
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
      body: JSON.stringify({
        model,
        max_tokens: maxTokens,
        system,
        tools: [tool],
        tool_choice: { type: "tool", name: tool.name },
        messages: [{ role: "user", content: userContent }],
      }),
    });
  } catch (e) {
    throw new AIError("Could not reach the AI service. Check the internet connection and try again.");
  }
  let data = null;
  try { data = await res.json(); } catch { /* fall through */ }
  if (!res.ok) {
    const msg = data?.error?.message || `status ${res.status}`;
    if (res.status === 401) throw new AIError("The AI key was rejected. Check it in Settings.");
    if (res.status === 429) throw new AIError("The AI service is busy or the account's limit was reached. Wait a minute and try again.");
    throw new AIError(`The AI service returned an error: ${msg}`);
  }
  const block = (data?.content || []).find((b) => b.type === "tool_use" && b.name === tool.name);
  if (!block) throw new AIError("The AI did not return a result in the expected form. Try again.");
  if (data.stop_reason === "max_tokens") throw new AIError("The AI's answer was cut off because it was too long. Try a shorter document, or split it.");
  return block.input;
}

export async function testConnection({ apiKey, model, fetchImpl = fetch }) {
  const tool = { name: "ok", description: "Confirm", input_schema: { type: "object", properties: { ok: { type: "boolean" } }, required: ["ok"] } };
  const out = await callTool({ apiKey, model, system: "Reply using the tool.", userContent: "Confirm you can respond.", tool, maxTokens: 50, fetchImpl });
  return !!out.ok;
}
