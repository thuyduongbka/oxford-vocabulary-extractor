import { AnalyzeOutputSchema, type Analysis } from "./types";

/** The analysis prompt, shared by the server's AI calls and the copy-and-paste fallback. */
export const ANALYZE_SYSTEM = `You are an expert English teacher for Vietnamese learners (B1-C1).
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
- Analyse the corrected phrase as a whole. "headword" is the dictionary form of the WHOLE phrase: undo inflection
  only (managed -> manage, gave up -> give up), and keep every word the learner chose, including small words like
  to, on, up, of, at, for. Never cut a phrase down to its main word: "managed to V" -> "manage to do sth",
  "interested in" -> "be interested in", "ran out of" -> "run out of". Write placeholders as sb, sth, do sth,
  doing sth (V, Ving, someone, something -> do sth, doing sth, sb, sth). Meaning, examples, cloze and production
  are all about the whole phrase, not the main word alone.
- "type" is in lowercase English. For a single word give its part of speech (noun, verb, adjective, adverb,
  preposition, conjunction, pronoun, determiner, interjection), as used in the context sentence if one is given;
  if two are equally common, give both like "noun, verb". Never use just "word". For several words use
  idiom, phrasal verb, collocation, expression or slang.
- If a context sentence is given, explain the meaning in that context in "context_meaning_vi", otherwise use "".
- The cloze sentence must be NEW (not one of the examples), with exactly one "____" replacing the phrase as it appears inflected in that sentence; "answer" is the exact missing text.
- The production prompt is an everyday Vietnamese sentence whose natural English translation uses the phrase.
- Lists may be empty when nothing useful applies. Keep everything concise.`;

export function analyzeUser(phrase: string, context?: string | null) {
  let s = `Word/phrase: "${phrase.trim()}"`;
  if (context?.trim()) s += `\nContext sentence from the video: "${context.trim()}"`;
  return s;
}

/** The JSON shape, as a filled-in template, for chat apps that get no schema. */
const SHAPE = `{
  "corrected_input": "the input with mistakes fixed, or unchanged",
  "correction_note_vi": "",
  "headword": "dictionary form of the whole phrase, keeping words like to/on/up",
  "type": "noun | verb | adjective | adverb | ... for one word; idiom | phrasal verb | collocation | expression | slang for several",
  "ipa": "/US IPA/",
  "cefr": "A1 | A2 | B1 | B2 | C1 | C2",
  "meaning_vi": "nghĩa tiếng Việt ngắn gọn",
  "meaning_en": "short learner-dictionary definition",
  "context_meaning_vi": "",
  "patterns": ["grammar pattern"],
  "usage_notes_vi": "cách dùng, khi nào dùng",
  "register": "trang trọng | trung tính | thân mật | tiếng lóng",
  "examples": [{ "en": "example sentence", "vi": "bản dịch" }],
  "collocations": [],
  "synonyms": [],
  "antonyms": [],
  "common_mistakes": ["lỗi hay gặp, giải thích bằng tiếng Việt"],
  "related_forms": [],
  "memory_tip_vi": "mẹo nhớ",
  "cloze": { "sentence": "new sentence with ____", "answer": "text that fills ____", "hint_vi": "dịch cả câu" },
  "production": { "prompt_vi": "câu tiếng Việt để dịch", "answer_en": "model English answer" }
}`;

/** One prompt to paste into ChatGPT, Gemini or Claude when every API key fails. */
export function manualPrompt(phrase: string, context?: string | null) {
  return `${ANALYZE_SYSTEM}
- Give 3-4 examples.
- Reply with ONLY one JSON object, no other text, exactly in this shape (same keys):
${SHAPE}

${analyzeUser(phrase, context)}`;
}

const EMPTY: Analysis & { corrected_input: string; correction_note_vi: string } = {
  corrected_input: "",
  correction_note_vi: "",
  headword: "",
  type: "",
  ipa: "",
  cefr: "",
  meaning_vi: "",
  meaning_en: "",
  context_meaning_vi: "",
  patterns: [],
  usage_notes_vi: "",
  register: "",
  examples: [],
  collocations: [],
  synonyms: [],
  antonyms: [],
  common_mistakes: [],
  related_forms: [],
  memory_tip_vi: "",
  cloze: { sentence: "", answer: "", hint_vi: "" },
  production: { prompt_vi: "", answer_en: "" },
};

/**
 * Reads what a chat AI replied: tolerates code fences and text around the JSON, and fills fields it
 * left out. Throws a Vietnamese message when the reply cannot be used.
 */
export function parseManualAnalysis(text: string) {
  const start = text.indexOf("{");
  const end = text.lastIndexOf("}");
  if (start < 0 || end < start) throw new Error("Không thấy JSON trong nội dung đã dán.");
  let raw: unknown;
  try {
    raw = JSON.parse(text.slice(start, end + 1));
  } catch {
    throw new Error("JSON không hợp lệ. Hãy copy toàn bộ câu trả lời của AI, hoặc bảo AI trả lại đúng JSON.");
  }
  if (!raw || typeof raw !== "object") throw new Error("JSON không hợp lệ.");
  const r = raw as Record<string, unknown>;
  const obj = (v: unknown) => (v && typeof v === "object" && !Array.isArray(v) ? (v as Record<string, unknown>) : {});
  const filled = {
    ...EMPTY,
    ...r,
    cloze: { ...EMPTY.cloze, ...obj(r.cloze) },
    production: { ...EMPTY.production, ...obj(r.production) },
  };
  for (const k of Object.keys(EMPTY) as (keyof typeof EMPTY)[]) {
    if (filled[k] === null) (filled as Record<string, unknown>)[k] = EMPTY[k];
  }
  const parsed = AnalyzeOutputSchema.safeParse(filled);
  if (!parsed.success) {
    const fields = [...new Set(parsed.error.issues.map((i) => i.path.join(".")))].join(", ");
    throw new Error(`Kết quả thiếu hoặc sai kiểu ở: ${fields}`);
  }
  if (!parsed.data.headword.trim() || !parsed.data.meaning_vi.trim()) {
    throw new Error("Kết quả thiếu headword hoặc meaning_vi.");
  }
  return parsed.data;
}
