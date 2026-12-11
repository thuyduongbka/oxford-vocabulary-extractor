import "server-only";
import Anthropic from "@anthropic-ai/sdk";
import { betaZodOutputFormat } from "@anthropic-ai/sdk/helpers/beta/zod";
import * as z from "zod/v4";
import {
  AnalysisSchema,
  AnalyzeOutputSchema,
  GradeSchema,
  type Analysis,
  type Grade,
  type Provider,
  type Settings,
} from "./types";

const ENV_KEYS: Record<Provider, string> = {
  anthropic: "ANTHROPIC_API_KEY",
  openai: "OPENAI_API_KEY",
  gemini: "GEMINI_API_KEY",
};

/** Keys from environment variables are a local-development convenience only: once deployed,
 * every user must bring their own key so nobody spends someone else's quota. */
export function envKey(p: Provider): string | undefined {
  if (process.env.VERCEL || process.env.NODE_ENV === "production") return undefined;
  return process.env[ENV_KEYS[p]] || undefined;
}

export function resolveKey(settings: Settings, p: Provider): string {
  const key = settings.keys[p] || envKey(p);
  if (!key) throw new Error(`Chưa có API key cho ${label(p)}. Vào Cài đặt để dán key.`);
  return key;
}

export function label(p: Provider) {
  return p === "anthropic" ? "Claude" : p === "openai" ? "ChatGPT (OpenAI)" : "Gemini";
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
- If the input has a typo or is not the canonical form, put the canonical form in "headword".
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
): Promise<z.infer<T>> {
  const client = new Anthropic({ apiKey: key });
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
    });
    if (res.stop_reason === "refusal") {
      throw new Error("Claude từ chối trả lời yêu cầu này. Thử diễn đạt lại hoặc đổi model.");
    }
    if (res.stop_reason === "max_tokens") throw new Error("Câu trả lời bị cắt (max_tokens). Thử lại.");
    if (!res.parsed_output) throw new Error("Claude trả về dữ liệu không đúng định dạng. Thử lại.");
    return res.parsed_output as z.infer<T>;
  } catch (e) {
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
  const cleaned = text.trim().replace(/^```(?:json)?\s*/i, "").replace(/```\s*$/, "");
  let raw: unknown;
  try {
    raw = JSON.parse(cleaned);
  } catch {
    throw new Error(`${who} trả về JSON không hợp lệ. Thử lại.`);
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

/** fetch that retries once on temporary overload (500/502/503/504). */
async function fetchRetry(url: string, init: RequestInit): Promise<Response> {
  const res = await fetch(url, init);
  if (![500, 502, 503, 504].includes(res.status)) return res;
  await new Promise((r) => setTimeout(r, 2000));
  return fetch(url, init);
}

async function callOpenAI<T extends z.ZodType>(
  key: string,
  model: string,
  system: string,
  user: string,
  schema: T,
): Promise<z.infer<T>> {
  const res = await fetchRetry("https://api.openai.com/v1/chat/completions", {
    method: "POST",
    headers: { "Content-Type": "application/json", Authorization: `Bearer ${key}` },
    body: JSON.stringify({
      model,
      messages: [
        { role: "system", content: system + jsonInstruction(schema) },
        { role: "user", content: user },
      ],
      response_format: { type: "json_object" },
    }),
  });
  if (!res.ok) throw await httpError(res, "OpenAI");
  const j = await res.json();
  const text: string = j?.choices?.[0]?.message?.content ?? "";
  return parseJson(text, schema, "OpenAI");
}

async function callGemini<T extends z.ZodType>(
  key: string,
  model: string,
  system: string,
  user: string,
  schema: T,
): Promise<z.infer<T>> {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;
  const res = await fetchRetry(url, {
    method: "POST",
    headers: { "Content-Type": "application/json", "x-goog-api-key": key },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: system + jsonInstruction(schema) }] },
      contents: [{ role: "user", parts: [{ text: user }] }],
      generationConfig: { responseMimeType: "application/json" },
    }),
  });
  if (!res.ok) throw await httpError(res, "Gemini");
  const j = await res.json();
  const text: string = (j?.candidates?.[0]?.content?.parts ?? [])
    .map((p: { text?: string }) => p.text ?? "")
    .join("");
  if (!text) throw new Error("Gemini không trả về nội dung (có thể bị chặn bởi bộ lọc an toàn).");
  return parseJson(text, schema, "Gemini");
}

async function call<T extends z.ZodType>(settings: Settings, system: string, user: string, schema: T) {
  const p = settings.provider;
  const key = resolveKey(settings, p);
  const model = settings.models[p]?.trim();
  if (!model) throw new Error(`Chưa chọn model cho ${label(p)}. Vào Cài đặt để chọn.`);
  if (p === "anthropic") return callClaude(key, model, system, user, schema);
  if (p === "openai") return callOpenAI(key, model, system, user, schema);
  return callGemini(key, model, system, user, schema);
}

export async function analyzePhrase(
  settings: Settings,
  phrase: string,
  context?: string | null,
  deckNames: string[] = [],
): Promise<{ analysis: Analysis; suggestedDecks: string[] }> {
  const { suggested_decks, ...rest } = await call(
    settings,
    ANALYZE_SYSTEM,
    analyzeUser(phrase, context, deckNames),
    AnalyzeOutputSchema,
  );
  return { analysis: AnalysisSchema.parse(rest), suggestedDecks: cleanSuggestions(suggested_decks, deckNames) };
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
