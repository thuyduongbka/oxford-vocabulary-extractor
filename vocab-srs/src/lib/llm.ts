import "server-only";
import Anthropic from "@anthropic-ai/sdk";
import { betaZodOutputFormat } from "@anthropic-ai/sdk/helpers/beta/zod";
import * as z from "zod/v4";
import {
  AnalysisSchema,
  AnalyzeOutputSchema,
  GradeSchema,
  type AiKey,
  type Analysis,
  type Grade,
  type Provider,
  type Settings,
} from "./types";

const ENV_KEYS: Record<Provider, string> = {
  anthropic: "ANTHROPIC_API_KEY",
  openai: "OPENAI_API_KEY",
  gemini: "GEMINI_API_KEY",
  openrouter: "OPENROUTER_API_KEY",
  groq: "GROQ_API_KEY",
  mistral: "MISTRAL_API_KEY",
  cerebras: "CEREBRAS_API_KEY",
};

/** Providers that speak the OpenAI chat-completions API, with their base URL and display name. */
const OPENAI_COMPAT: Partial<Record<Provider, { base: string; name: string; jsonMode: boolean }>> = {
  openai: { base: "https://api.openai.com/v1", name: "OpenAI", jsonMode: true },
  // many free OpenRouter models reject response_format, so there the prompt alone asks for JSON
  openrouter: { base: "https://openrouter.ai/api/v1", name: "OpenRouter", jsonMode: false },
  groq: { base: "https://api.groq.com/openai/v1", name: "Groq", jsonMode: true },
  mistral: { base: "https://api.mistral.ai/v1", name: "Mistral", jsonMode: true },
  cerebras: { base: "https://api.cerebras.ai/v1", name: "Cerebras", jsonMode: true },
};

/** Keys from environment variables are a local-development convenience only: once deployed,
 * every user must bring their own key so nobody spends someone else's quota. */
export function envKey(p: Provider): string | undefined {
  if (process.env.VERCEL || process.env.NODE_ENV === "production") return undefined;
  return process.env[ENV_KEYS[p]] || undefined;
}

/** Models used for keys from environment variables (local development). */
const ENV_MODELS: Record<Provider, string> = {
  anthropic: "claude-opus-5-5",
  openai: "gpt-5-mini",
  gemini: "gemini-flash-latest",
  openrouter: "openrouter/free",
  groq: "openai/gpt-oss-120b",
  mistral: "mistral-small-latest",
  cerebras: "gpt-oss-120b",
};

/** The keys to try, highest priority first. Locally, environment keys stand in when none is saved. */
export function aiChain(settings: Settings): AiKey[] {
  if (settings.aiKeys.length > 0) return settings.aiKeys;
  return (Object.keys(ENV_KEYS) as Provider[]).flatMap((p) => {
    const key = envKey(p);
    return key ? [{ id: `env-${p}`, provider: p, key, model: ENV_MODELS[p] }] : [];
  });
}

export function keyHint(key: string) {
  return key ? `…${key.slice(-4)}` : "";
}

export function label(p: Provider) {
  if (p === "anthropic") return "Claude";
  if (p === "openai") return "ChatGPT (OpenAI)";
  if (p === "gemini") return "Gemini";
  return OPENAI_COMPAT[p]!.name;
}

// ---------------------------------------------------------------------------
// Prompts
// ---------------------------------------------------------------------------

const ANALYZE_SYSTEM = `You are an expert English teacher for Vietnamese learners (B1-C1).
The learner collects words and phrases they hear in YouTube videos and wants to remember and USE them.
Analyse the given English word or phrase and reply in the requested JSON format.
Rules:
- All explanations (fields ending in _vi, register, common_mistakes) are in natural Vietnamese.
- Examples must be natural, modern, spoken-style English a native speaker would really say, with accurate Vietnamese translations.
- First check the input itself. Learners often type from memory, so fix: spelling mistakes ("recieve" -> "receive"),
  wrong word forms or particles ("look forward to see" -> "look forward to seeing", "depend of" -> "depend on"),
  misremembered idioms ("piece of cakes" -> "piece of cake", "once in a blue sky" -> "once in a blue moon"), and
  words that run together or are split wrongly. If the input is Vietnamese, use the English word or phrase that
  best matches it. Put the fixed input in "corrected_input", changing only what is wrong: keep the learner's
  wording, tense and inflection when they are correct (never turn "gave up" into "give up"). When nothing is wrong,
  copy the input unchanged. In "correction_note_vi" say briefly in Vietnamese what was fixed, or "" if nothing.
- Analyse the corrected phrase. "headword" is its canonical dictionary form.
- If a context sentence is given, explain the meaning in that context in "context_meaning_vi", otherwise use "".
- The cloze sentence must be NEW (not one of the examples), with exactly one "____" replacing the phrase as it appears inflected in that sentence; "answer" is the exact missing text.
- The production prompt is an everyday Vietnamese sentence whose natural English translation uses the phrase.
- Lists may be empty when nothing useful applies. Keep everything concise.
- "suggested_decks": the learner groups words into decks (bộ thẻ) by topic or source. Pick up to 3 of the
  learner's existing deck names that fit, copied exactly. If none fits, you may suggest ONE new short deck
  name in Vietnamese for the topic (e.g. "Công việc", "Cảm xúc"). Never suggest a deck that only repeats the
  word type or CEFR level (the app filters by those already). Use [] when unsure.`;

function analyzeUser(phrase: string, context?: string | null, deckNames: string[] = []) {
  let s = `Word/phrase: "${phrase.trim()}"`;
  if (context?.trim()) s += `\nContext sentence from the video: "${context.trim()}"`;
  s += `\nLearner's decks: ${JSON.stringify(deckNames.slice(0, 50))}`;
  return s;
}

const GRADE_SYSTEM = `You are an encouraging but precise English teacher for a Vietnamese learner.
Grade the learner's English answer for an exercise practising one target phrase.
- "correct": natural and grammatical, uses the target phrase correctly (minor punctuation/capitalisation is fine).
- "almost": meaning is right but there is a small grammar/word-form/article error, or the phrase is slightly off.
- "incorrect": wrong meaning, or the target phrase is missing or misused.
Feedback is 1-3 short sentences in Vietnamese. Reply in the requested JSON format.`;

function gradeUser(input: { phrase: string; task: string; expected: string; answer: string }) {
  return `Target phrase: "${input.phrase}"
Exercise: ${input.task}
Model answer: ${input.expected}
Learner's answer: ${input.answer}`;
}

// ---------------------------------------------------------------------------
// Provider calls
// ---------------------------------------------------------------------------

/** Models that accept output_config.effort. */
function claudeSupportsEffort(model: string) {
  return /claude-(opus-(4-[5-9]|5)|sonnet-(4-6|5)|haiku-5|fable|mythos)/.test(model);
}
/** Models that accept server-side refusal fallbacks with fallbacks: "default". */
function claudeSupportsFallbacks(model: string) {
  return /^claude-(opus-5|sonnet-5-5|fable-5|mythos-5)/.test(model);
}

async function callClaude<T extends z.ZodType>(
  key: string,
  model: string,
  system: string,
  user: string,
  schema: T,
  retry: boolean,
  signal: AbortSignal,
): Promise<z.infer<T>> {
  // with another key to fall back to, failing fast beats waiting through retries
  const client = new Anthropic({ apiKey: key, maxRetries: retry ? 2 : 0 });
  const useFallbacks = claudeSupportsFallbacks(model);
  try {
    const res = await client.beta.messages.parse({
      model,
      max_tokens: 16000,
      system,
      messages: [{ role: "user", content: user }],
      output_config: {
        format: betaZodOutputFormat(schema),
        ...(claudeSupportsEffort(model) ? { effort: "low" as const } : {}),
      },
      ...(useFallbacks
        ? { betas: ["server-side-fallback-2026-07-01"], fallbacks: "default" as const }
        : {}),
    }, { signal });
    if (res.stop_reason === "refusal") {
      throw new Error("Claude từ chối trả lời yêu cầu này. Thử diễn đạt lại hoặc đổi model.");
    }
    if (res.stop_reason === "max_tokens") throw new Error("Câu trả lời bị cắt (max_tokens). Thử lại.");
    if (!res.parsed_output) throw new Error("Claude trả về dữ liệu không đúng định dạng. Thử lại.");
    return res.parsed_output as z.infer<T>;
  } catch (e) {
    if (signal.aborted) throw e;
    if (e instanceof Anthropic.AuthenticationError) throw new Error("API key Claude không hợp lệ.");
    if (e instanceof Anthropic.PermissionDeniedError) throw new Error("API key Claude không có quyền dùng model này.");
    if (e instanceof Anthropic.NotFoundError) throw new Error(`Không tìm thấy model Claude "${model}".`);
    if (e instanceof Anthropic.PaymentRequiredError) throw new Error("Tài khoản Claude API hết credit. Nạp thêm ở console.anthropic.com.");
    if (e instanceof Anthropic.RateLimitError) throw new Error("Claude đang giới hạn tốc độ (rate limit). Đợi chút rồi thử lại.");
    if (e instanceof Anthropic.APIConnectionError) throw new Error("Không kết nối được tới Claude API.");
    if (e instanceof Anthropic.APIError) throw new Error(`Lỗi Claude API (${e.status}): ${e.message}`);
    throw e;
  }
}

function jsonInstruction(schema: z.ZodType) {
  return `\n\nReturn ONLY a JSON object (no markdown) that matches this JSON Schema:\n${JSON.stringify(
    z.toJSONSchema(schema),
  )}`;
}

function parseJson<T extends z.ZodType>(text: string, schema: T, who: string): z.infer<T> {
  // reasoning models on some providers put their thinking in <think> tags before the answer
  const cleaned = text
    .replace(/<think>[\s\S]*?<\/think>/gi, "")
    .trim()
    .replace(/^```(?:json)?\s*/i, "")
    .replace(/```\s*$/, "");
  let raw: unknown;
  try {
    raw = JSON.parse(cleaned);
  } catch {
    // models without a JSON mode sometimes wrap the object in a sentence
    const start = cleaned.indexOf("{");
    const end = cleaned.lastIndexOf("}");
    try {
      if (start < 0 || end <= start) throw new Error();
      raw = JSON.parse(cleaned.slice(start, end + 1));
    } catch {
      throw new Error(`${who} trả về JSON không hợp lệ. Thử lại hoặc đổi model.`);
    }
  }
  const parsed = schema.safeParse(raw);
  if (!parsed.success) throw new Error(`${who} trả về thiếu trường dữ liệu. Thử lại hoặc đổi model.`);
  return parsed.data;
}

async function httpError(res: Response, who: string): Promise<Error> {
  let detail = "";
  try {
    const j = await res.json();
    detail = j?.error?.message ?? JSON.stringify(j).slice(0, 300);
  } catch {
    detail = res.statusText;
  }
  if (res.status === 401 || res.status === 403 || /api key not valid|invalid api key/i.test(detail)) return new Error(`API key ${who} không hợp lệ hoặc không có quyền: ${detail}`);
  if (res.status === 404) return new Error(`${who}: không tìm thấy model. ${detail}`);
  if (res.status === 429) return new Error(`${who} đang giới hạn tốc độ / hết quota: ${detail}`);
  if (res.status === 503 || res.status === 529) {
    return new Error(`${who}: model đang quá tải. Thử lại sau ít phút hoặc chọn model khác trong Cài đặt.`);
  }
  return new Error(`Lỗi ${who} (${res.status}): ${detail}`);
}

/** fetch that retries once on temporary overload (500/502/503/504), unless another key can take over. */
async function fetchRetry(url: string, init: RequestInit, retry: boolean): Promise<Response> {
  const res = await fetch(url, init);
  if (!retry || ![500, 502, 503, 504].includes(res.status)) return res;
  await new Promise((r) => setTimeout(r, 2000));
  init.signal?.throwIfAborted();
  return fetch(url, init);
}

/** OpenAI and every provider with the same chat-completions API. */
async function callOpenAICompat<T extends z.ZodType>(
  p: Provider,
  key: string,
  model: string,
  system: string,
  user: string,
  schema: T,
  retry: boolean,
  signal: AbortSignal,
): Promise<z.infer<T>> {
  const { base, name, jsonMode } = OPENAI_COMPAT[p]!;
  const res = await fetchRetry(`${base}/chat/completions`, {
    method: "POST",
    signal,
    headers: { "Content-Type": "application/json", Authorization: `Bearer ${key}` },
    body: JSON.stringify({
      model,
      messages: [
        { role: "system", content: system + jsonInstruction(schema) },
        { role: "user", content: user },
      ],
      ...(jsonMode ? { response_format: { type: "json_object" } } : {}),
    }),
  }, retry);
  if (!res.ok) throw await httpError(res, name);
  const j = await res.json();
  // OpenRouter can answer 200 with an error from the upstream model
  if (j?.error) throw new Error(`Lỗi ${name}: ${j.error.message ?? JSON.stringify(j.error).slice(0, 300)}`);
  const text: string = j?.choices?.[0]?.message?.content ?? "";
  if (!text) throw new Error(`${name} không trả về nội dung. Thử lại hoặc đổi model.`);
  return parseJson(text, schema, name);
}

async function callGemini<T extends z.ZodType>(
  key: string,
  model: string,
  system: string,
  user: string,
  schema: T,
  retry: boolean,
  signal: AbortSignal,
): Promise<z.infer<T>> {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;
  const res = await fetchRetry(url, {
    method: "POST",
    signal,
    headers: { "Content-Type": "application/json", "x-goog-api-key": key },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: system + jsonInstruction(schema) }] },
      contents: [{ role: "user", parts: [{ text: user }] }],
      generationConfig: { responseMimeType: "application/json" },
    }),
  }, retry);
  if (!res.ok) throw await httpError(res, "Gemini");
  const j = await res.json();
  const text: string = (j?.candidates?.[0]?.content?.parts ?? [])
    .map((p: { text?: string }) => p.text ?? "")
    .join("");
  if (!text) throw new Error("Gemini không trả về nội dung (có thể bị chặn bởi bộ lọc an toàn).");
  return parseJson(text, schema, "Gemini");
}

function callOne<T extends z.ZodType>(
  k: AiKey,
  system: string,
  user: string,
  schema: T,
  retry: boolean,
  signal: AbortSignal,
) {
  const model = k.model.trim();
  if (!model) throw new Error(`Chưa chọn model cho key ${label(k.provider)} ${keyHint(k.key)}.`);
  if (k.provider === "anthropic") return callClaude(k.key, model, system, user, schema, retry, signal);
  if (k.provider === "gemini") return callGemini(k.key, model, system, user, schema, retry, signal);
  return callOpenAICompat(k.provider, k.key, model, system, user, schema, retry, signal);
}

/** Time for the whole key chain: must stay below maxDuration (60s) of /api/analyze and /api/grade,
 * or the platform cuts the request with a 504 before the next key gets a chance. */
const TOTAL_BUDGET_MS = 55_000;
/** Longest one key may take while other keys are still waiting; the last key gets all time left. */
const PER_KEY_TIMEOUT_MS = 25_000;
/** Below this, starting another call is pointless. */
const MIN_ATTEMPT_MS = 3_000;

/**
 * Tries the user's keys in priority order. Any failure (bad key, no credit, rate limit, overload,
 * timeout, unusable output) moves on to the next key; only when every key failed is the error shown.
 */
async function call<T extends z.ZodType>(settings: Settings, system: string, user: string, schema: T) {
  const chain = aiChain(settings);
  if (chain.length === 0) throw new Error("Chưa có API key AI nào. Vào Cài đặt để thêm key.");
  const deadline = Date.now() + TOTAL_BUDGET_MS;
  const failures: string[] = [];
  for (const [i, k] of chain.entries()) {
    const last = i === chain.length - 1;
    const left = deadline - Date.now();
    if (left < MIN_ATTEMPT_MS) {
      failures.push(`${i + 1}. ${label(k.provider)} ${keyHint(k.key)}: bỏ qua vì đã hết thời gian chờ.`);
      continue;
    }
    const ms = last ? left : Math.min(PER_KEY_TIMEOUT_MS, left);
    const signal = AbortSignal.timeout(ms);
    try {
      return await callOne(k, system, user, schema, last, signal);
    } catch (e) {
      const err = signal.aborted
        ? new Error(`${label(k.provider)} không phản hồi sau ${Math.round(ms / 1000)} giây (timeout). Thử lại hoặc đổi model.`)
        : (e as Error);
      const msg = err.message;
      if (chain.length === 1) throw err;
      failures.push(`${i + 1}. ${label(k.provider)} ${keyHint(k.key)} (${k.model || "chưa chọn model"}): ${msg}`);
      if (!last) console.warn(`[ai] key ${i + 1}/${chain.length} (${k.provider}) failed, trying the next: ${msg}`);
    }
  }
  throw new Error(`Tất cả ${chain.length} key AI đều lỗi:\n${failures.join("\n")}`);
}

export async function analyzePhrase(
  settings: Settings,
  phrase: string,
  context?: string | null,
  deckNames: string[] = [],
): Promise<{ analysis: Analysis; suggestedDecks: string[]; corrected: string; correctionNote: string }> {
  const { suggested_decks, corrected_input, correction_note_vi, ...rest } = await call(
    settings,
    ANALYZE_SYSTEM,
    analyzeUser(phrase, context, deckNames),
    AnalyzeOutputSchema,
  );
  return {
    analysis: AnalysisSchema.parse(rest),
    suggestedDecks: cleanSuggestions(suggested_decks, deckNames),
    corrected: corrected_input.trim().slice(0, 200),
    correctionNote: correction_note_vi.trim(),
  };
}

/** Existing names exactly as the user wrote them, plus at most one short new name. */
function cleanSuggestions(raw: string[], deckNames: string[]): string[] {
  const byLower = new Map(deckNames.map((n) => [n.toLowerCase(), n]));
  const out: string[] = [];
  let newOnes = 0;
  for (const s of raw) {
    const name = s.trim();
    if (!name || name.length > 40) continue;
    const existing = byLower.get(name.toLowerCase());
    if (existing) {
      if (!out.includes(existing)) out.push(existing);
    } else if (newOnes === 0) {
      out.push(name);
      newOnes++;
    }
  }
  return out.slice(0, 4);
}

export function gradeAnswer(
  settings: Settings,
  input: { phrase: string; task: string; expected: string; answer: string },
): Promise<Grade> {
  return call(settings, GRADE_SYSTEM, gradeUser(input), GradeSchema);
}

// ---------------------------------------------------------------------------
// Model listing (so the user can pick a model without knowing exact ids)
// ---------------------------------------------------------------------------

export async function listModels(p: Provider, key: string): Promise<string[]> {
  if (p === "anthropic") {
    const client = new Anthropic({ apiKey: key });
    const ids: string[] = [];
    try {
      for await (const m of client.models.list()) ids.push(m.id);
    } catch (e) {
      if (e instanceof Anthropic.AuthenticationError) throw new Error("API key Claude không hợp lệ.");
      throw e;
    }
    return ids;
  }
  if (p === "openai") {
    const res = await fetch("https://api.openai.com/v1/models", {
      headers: { Authorization: `Bearer ${key}` },
    });
    if (!res.ok) throw await httpError(res, "OpenAI");
    const j = await res.json();
    return (j.data as { id: string }[])
      .map((m) => m.id)
      .filter((id) => /^(gpt|o\d|chatgpt)/.test(id) && !/(audio|realtime|tts|transcribe|image|search|embedding)/.test(id))
      .sort()
      .reverse();
  }
  const compat = OPENAI_COMPAT[p];
  if (compat) {
    const res = await fetch(`${compat.base}/models`, { headers: { Authorization: `Bearer ${key}` } });
    if (!res.ok) throw await httpError(res, compat.name);
    const j = await res.json();
    let ids = ((j.data ?? []) as { id: string }[]).map((m) => m.id);
    if (p === "openrouter") {
      // OpenRouter's model list is public, so check the key separately; then show the free models only
      const me = await fetch(`${compat.base}/key`, { headers: { Authorization: `Bearer ${key}` } });
      if (!me.ok) throw await httpError(me, compat.name);
      ids = ["openrouter/free", ...ids.filter((id) => id.endsWith(":free"))];
    }
    return ids
      .filter((id) => !/(embed|whisper|tts|audio|moderation|guard|ocr|image|vision-only|transcribe)/i.test(id))
      .sort();
  }
  const res = await fetch("https://generativelanguage.googleapis.com/v1beta/models?pageSize=200", {
    headers: { "x-goog-api-key": key },
  });
  if (!res.ok) throw await httpError(res, "Gemini");
  const j = await res.json();
  return (j.models as { name: string; supportedGenerationMethods?: string[] }[])
    .filter((m) => m.supportedGenerationMethods?.includes("generateContent"))
    .map((m) => m.name.replace(/^models\//, ""))
    .filter(
      (id) =>
        /gemini/.test(id) &&
        !/(embedding|image|tts|audio|live|banana|robotics|computer-use|transcribe|customtools)/.test(id),
    );
}
