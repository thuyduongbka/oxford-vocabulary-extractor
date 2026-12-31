import * as z from "zod/v4";

// ---------- AI analysis of a word / phrase ----------

export const AnalysisSchema = z.object({
  headword: z
    .string()
    .describe("Canonical dictionary form, e.g. \"follow in sb's footsteps\""),
  type: z
    .string()
    .describe(
      "For a single word its part of speech: noun | verb | adjective | adverb | preposition | conjunction | pronoun | determiner | interjection " +
        "(both, comma-separated, if two are common, e.g. \"noun, verb\"). For several words: idiom | phrasal verb | collocation | expression | slang",
    ),
  ipa: z.string().describe("IPA pronunciation of the headword (US)"),
  cefr: z.string().describe("Estimated CEFR level: A1, A2, B1, B2, C1 or C2"),
  meaning_vi: z.string().describe("Short, natural Vietnamese meaning"),
  meaning_en: z.string().describe("Short English definition (learner dictionary style)"),
  context_meaning_vi: z
    .string()
    .describe("Vietnamese meaning in the user's context sentence; empty string if no context given"),
  patterns: z.array(z.string()).describe("Grammar patterns, e.g. \"follow in the footsteps of sb\""),
  usage_notes_vi: z.string().describe("How and when to use it, in Vietnamese"),
  register: z.string().describe("Register in Vietnamese: trang trọng / trung tính / thân mật / tiếng lóng"),
  examples: z
    .array(z.object({ en: z.string(), vi: z.string() }))
    .describe("3-4 natural example sentences with Vietnamese translations"),
  collocations: z.array(z.string()),
  synonyms: z.array(z.string()),
  antonyms: z.array(z.string()),
  common_mistakes: z.array(z.string()).describe("Typical learner mistakes, explained in Vietnamese"),
  related_forms: z.array(z.string()).describe("Word family / related forms"),
  memory_tip_vi: z.string().describe("A short memory tip in Vietnamese"),
  cloze: z
    .object({
      sentence: z.string().describe("New example sentence with the target phrase replaced by ____"),
      answer: z.string().describe("Exact text that fills the ____"),
      hint_vi: z.string().describe("Vietnamese translation of the full sentence"),
    })
    .describe("Fill-in-the-blank exercise"),
  production: z
    .object({
      prompt_vi: z.string().describe("A Vietnamese sentence the learner should translate using the phrase"),
      answer_en: z.string().describe("A model English translation using the phrase"),
    })
    .describe("Vietnamese -> English production exercise"),
});
export type Analysis = z.infer<typeof AnalysisSchema>;

/** What the AI returns: the analysis plus the corrected input, which is per request and never
 * stored with the shared analysis. */
export const AnalyzeOutputSchema = AnalysisSchema.extend({
  corrected_input: z
    .string()
    .describe("The learner's input with its mistakes fixed, or the input unchanged when it is already correct")
    .default(""),
  correction_note_vi: z
    .string()
    .describe("What was fixed and why, briefly in Vietnamese; empty string when nothing was fixed")
    .default(""),
});

export const GradeSchema = z.object({
  verdict: z.enum(["correct", "almost", "incorrect"]),
  feedback_vi: z.string().describe("Short feedback in Vietnamese: what is right / wrong"),
  corrected: z.string().describe("Corrected version of the learner's answer (or the answer itself if correct)"),
});
export type Grade = z.infer<typeof GradeSchema>;

// ---------- Stored data ----------

export type CardKind = "recognition" | "cloze" | "production";

export interface User {
  id: string;
  email: string;
  password_hash: string;
  created_at: string;
}

/** One AI analysis per phrase, shared by every user who saves that phrase. */
export interface SharedWord {
  id: string;
  phrase: string;
  analysis: Analysis;
  created_by: string | null;
  created_at: string;
}

/** A phrase in one user's notebook: points at a SharedWord plus the user's own notes. */
export interface UserWordRow {
  id: string;
  user_id: string;
  word_id: string;
  context: string | null;
  source_url: string | null;
  context_meaning_vi: string | null;
  created_at: string;
}

/** What the app shows: the shared analysis merged with this user's notes. `id` is the shared word id. */
export interface Word {
  id: string;
  phrase: string;
  analysis: Analysis;
  context: string | null;
  source_url: string | null;
  created_at: string;
}

/** Bộ thẻ: a named group of words in one user's notebook. */
export interface Deck {
  id: string;
  user_id: string;
  name: string;
  created_at: string;
  /** the deck this one sits inside, or null/absent at the top level */
  parent_id?: string | null;
}

export interface DeckWordRow {
  deck_id: string;
  user_id: string;
  word_id: string;
  created_at: string;
}

/** ts-fsrs Card serialized to JSON (dates as ISO strings). */
export interface FsrsState {
  due: string;
  stability: number;
  difficulty: number;
  elapsed_days: number;
  scheduled_days: number;
  learning_steps: number;
  reps: number;
  lapses: number;
  state: number;
  last_review?: string | null;
}

export interface CardRow {
  id: string;
  user_id: string;
  word_id: string;
  kind: CardKind;
  fsrs: FsrsState;
  due: string;
  state: number; // 0 New, 1 Learning, 2 Review, 3 Relearning
  created_at: string;
}

export interface ReviewLogRow {
  user_id: string;
  card_id: string;
  rating: number;
  prev_state: number;
  reviewed_at: string;
}

/** AI providers. openrouter, groq, mistral and cerebras speak the OpenAI chat-completions API. */
export const PROVIDERS = ["anthropic", "openai", "gemini", "openrouter", "groq", "mistral", "cerebras"] as const;
export type Provider = (typeof PROVIDERS)[number];

/** One API key the user added. The list order is the priority: the first key is tried first,
 * and when a call with it fails the next one is tried, and so on. */
export interface AiKey {
  id: string;
  provider: Provider;
  key: string;
  model: string;
}

export const MAX_AI_KEYS = 10;

export interface Settings {
  aiKeys: AiKey[];
  newPerDay: number;
  /** Reminder times, local "HH:MM" in 15-minute steps, e.g. ["08:00", "21:30"]. */
  notifyTimes: string[];
  timezone: string;
  /** "2026-12-11T21:30": the last reminder sent, so frequent cron calls never repeat one. */
  lastNotifiedSlot?: string;

  /** Word-of-the-moment notifications: every N hours (0 = off) between wordFrom and wordTo. */
  wordEveryHours: number;
  wordFrom: string;
  wordTo: string;
  lastWordSlot?: string;
  /** Recently pushed word ids, newest first, so the same word doesn't come back too soon. */
  recentWordIds?: string[];

  /** Shown at the top of the study report and its shared link (never the email). */
  displayName?: string;
  /** A short line under the name, e.g. a goal. */
  bio?: string;
}

export const DEFAULT_SETTINGS: Settings = {
  aiKeys: [],
  newPerDay: 15,
  notifyTimes: ["08:00", "20:00"],
  timezone: "Asia/Ho_Chi_Minh",
  wordEveryHours: 0,
  wordFrom: "08:00",
  wordTo: "22:00",
};


/** An AI key as sent to the browser: never the key itself, only its last characters. */
export interface PublicAiKey {
  id: string;
  provider: Provider;
  model: string;
  hint: string;
}

/** Settings as sent to the browser. */
export interface PublicSettings extends Omit<Settings, "aiKeys"> {
  aiKeys: PublicAiKey[];
  /** local development only: providers with a key in an environment variable */
  envProviders: Provider[];
}
