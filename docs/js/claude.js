// Direct call from the add-in to the AI provider, using the firm's own key.
// No server of ours is involved.

const API_URL = "https://api.anthropic.com/v1/messages";

export const MODELS = [
  { id: "claude-sonnet-5-5", label: "Claude Sonnet 5.5 (recommended)" },
  { id: "claude-opus-5-5", label: "Claude Opus 5.5 (most thorough, slower)" },
  { id: "claude-haiku-5-5", label: "Claude Haiku 5.5 (fastest, lowest cost)" },
];

export class AIError extends Error {}

// How each model is asked for a fixed-format answer. Newer models (e.g. Claude Sonnet 5.5 and Opus 5.5)
// refuse a forced tool choice; for them we use structured outputs (output_config.format), which return
// JSON matching the schema in a text block. Older or smaller models use a forced tool call.
// The method that worked is remembered per model for the rest of the session.
const METHOD = new Map();
const STRUCTURED_FIRST = /^claude-(sonnet|opus|fable|mythos)-5/;

function strictSchema(schema) {
  if (Array.isArray(schema)) return schema.map(strictSchema);
  if (!schema || typeof schema !== "object") return schema;
  const out = {};
  for (const [k, v] of Object.entries(schema)) out[k] = (k === "properties") ? Object.fromEntries(Object.entries(v).map(([pk, pv]) => [pk, strictSchema(pv)])) : strictSchema(v);
  if (out.type === "object") out.additionalProperties = false;
  return out;
}

// Anthropic's server-side refusal fallback: when a model's safety classifier declines a request (sometimes a
// false positive on ordinary contract wording), the API retries it on the fallback model Anthropic recommends.
// Claude Haiku 5.5 has no server-side fallback, so the setting is left off for it.
const FALLBACK_BETA = "server-side-fallback-2026-07-01";
const NO_FALLBACK = new Set();
function supportsFallback(model) { return !/^claude-haiku-5/.test(model) && !NO_FALLBACK.has(model); }

export let lastAnswer = { model: null, fallbackFrom: null, id: null };

async function post(fetchImpl, apiKey, body) {
  try { return await postOnce(fetchImpl, apiKey, body); }
  catch (e) {
    // If the browser blocks the beta header, carry on without the fallback setting.
    if (!body.fallbacks) throw e;
    NO_FALLBACK.add(body.model);
    const { fallbacks, ...rest } = body;
    return postOnce(fetchImpl, apiKey, rest);
  }
}

async function postOnce(fetchImpl, apiKey, body) {
  let res;
  const extra = body.fallbacks ? { "anthropic-beta": FALLBACK_BETA } : {};
  try {
    res = await fetchImpl(API_URL, {
      method: "POST",
      headers: {
        "content-type": "application/json",
        "x-api-key": apiKey,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true",
        ...extra,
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

function textOf(data) {
  return (data?.content || []).filter((b) => b.type === "text").map((b) => b.text).join("\n");
}

function jsonFromText(text) {
  const t = String(text || "").replace(/^```(?:json)?\s*/i, "").replace(/```\s*$/, "");
  try { return JSON.parse(t); } catch { /* try the outermost object */ }
  const a = t.indexOf("{"), b = t.lastIndexOf("}");
  if (a >= 0 && b > a) { try { return JSON.parse(t.slice(a, b + 1)); } catch { /* not JSON */ } }
  return null;
}

function requestFor(method, { model, maxTokens, system, userContent, tool }) {
  const base = { model, max_tokens: maxTokens, messages: [{ role: "user", content: userContent }] };
  if (supportsFallback(model)) base.fallbacks = "default";
  if (method === "structured") {
    return { ...base, system: `${system}\n\nAnswer only with the JSON object described by the output schema (${tool.description})`, output_config: { format: { type: "json_schema", schema: strictSchema(tool.input_schema) } } };
  }
  if (method === "forced") return { ...base, system, tools: [tool], tool_choice: { type: "tool", name: tool.name } };
  return { ...base, system: `${system}\n\nYou must give your answer by calling the ${tool.name} tool exactly once. Do not answer in plain text.`, tools: [tool], tool_choice: { type: "auto" } };
}

function resultFrom(method, data, tool) {
  if (method === "structured") return jsonFromText(textOf(data));
  const block = (data?.content || []).find((b) => b.type === "tool_use" && b.name === tool.name);
  return block ? block.input : jsonFromText(textOf(data));
}

// A 400 that says this way of asking is not supported (as opposed to a problem with the content).
function isMethodRefusal(status, msg) {
  return status === 400 && /tool_choice|output_config|output_format|json_schema|schema|not supported/i.test(msg || "");
}

/**
 * Ask the model for an answer in the shape of one tool's input schema, and return it.
 */
export async function callTool({ apiKey, model, system, userContent, tool, maxTokens = 8000, fetchImpl = fetch }) {
  if (!apiKey) throw new AIError("No AI key is set. Add it in Settings.");
  const known = METHOD.get(model);
  const order = known ? [known] : (STRUCTURED_FIRST.test(model) ? ["structured", "forced", "auto"] : ["forced", "structured", "auto"]);
  let res, data, method, lastRefusal = "";
  for (method of order) {
    ({ res, data } = await post(fetchImpl, apiKey, requestFor(method, { model, maxTokens, system, userContent, tool })));
    if (!res.ok && res.status === 400 && /fallback/i.test(data?.error?.message || "") && supportsFallback(model)) {
      NO_FALLBACK.add(model);
      ({ res, data } = await post(fetchImpl, apiKey, requestFor(method, { model, maxTokens, system, userContent, tool })));
    }
    if (res.ok || !isMethodRefusal(res.status, data?.error?.message)) break;
    lastRefusal = data?.error?.message || "";
  }
  if (!res.ok) {
    const msg = data?.error?.message || lastRefusal || `status ${res.status}`;
    if (res.status === 401) throw new AIError("The AI key was rejected. Check it in Settings.");
    if (res.status === 429) throw new AIError("The AI service is busy or the account's limit was reached. Wait a minute and try again.");
    throw new AIError(`The AI service returned an error: ${msg}`);
  }
  METHOD.set(model, method);
  const fb = (data?.content || []).find((b) => b.type === "fallback");
  lastAnswer = { model: data?.model || model, fallbackFrom: fb ? (fb.from?.model || model) : null, id: data?.id || null };
  if (data?.stop_reason === "max_tokens") throw new AIError("The AI's answer was cut off because it was too long. Try a shorter document, or split it.");
  if (data?.stop_reason === "refusal") {
    const detail = [data?.stop_details && JSON.stringify(data.stop_details), textOf(data).slice(0, 160).replace(/\s+/g, " ")].filter(Boolean).join("; ");
    const err = new AIError(`The AI declined to process this content (model: ${data?.model || model}${supportsFallback(model) ? ", fallback model also tried" : ""}${data?.id ? `; message id ${data.id}` : ""}${detail ? `; ${detail}` : ""}).`);
    err.declined = true;
    throw err;
  }
  const out = resultFrom(method, data, tool);
  if (!out || typeof out !== "object") {
    const snippet = textOf(data).slice(0, 160).replace(/\s+/g, " ");
    throw new AIError(`The AI did not return a result in the expected form (method: ${method}, stop: ${data?.stop_reason || "unknown"}${snippet ? `, began: "${snippet}"` : ""}). Try again, and tell us if it repeats.`);
  }
  return out;
}

export async function testConnection({ apiKey, model, fetchImpl = fetch }) {
  const tool = { name: "ok", description: "Confirm", input_schema: { type: "object", properties: { ok: { type: "boolean" } }, required: ["ok"] } };
  const out = await callTool({ apiKey, model, system: "Reply using the tool.", userContent: "Confirm you can respond.", tool, maxTokens: 50, fetchImpl });
  return !!out.ok;
}
