import "server-only";
import { db } from "./db";
import type { PushPayload } from "./push";
import { parseTime, TIME_STEP_MIN } from "./time";
import type { Settings, Word } from "./types";

/**
 * The word-push time slot that started in the last 15 minutes, or null.
 * Slots are wordFrom, wordFrom + N h, … up to wordTo (the window may cross midnight).
 */
export function currentWordSlot(s: Settings, nowMinutes: number): string | null {
  const from = parseTime(s.wordFrom);
  const to = parseTime(s.wordTo);
  if (!s.wordEveryHours || from === null || to === null) return null;
  const sinceFrom = (nowMinutes - from + 1440) % 1440;
  const windowLen = (to - from + 1440) % 1440 || 1440;
  if (sinceFrom > windowLen) return null;
  const step = s.wordEveryHours * 60;
  const intoStep = sinceFrom % step;
  if (intoStep >= TIME_STEP_MIN) return null;
  const slotMin = (from + sinceFrom - intoStep) % 1440;
  return `${String(Math.floor(slotMin / 60)).padStart(2, "0")}:${String(slotMin % 60).padStart(2, "0")}`;
}

/** A random word from the notebook, avoiding the ones shown most recently. */
export async function pickWord(userId: string, recent: string[] = []): Promise<Word | null> {
  const words = await db().listWords(userId);
  if (words.length === 0) return null;
  const avoid = new Set(recent.slice(0, Math.max(0, Math.min(recent.length, words.length - 1))));
  const pool = words.filter((w) => !avoid.has(w.id));
  return pool[Math.floor(Math.random() * pool.length)] ?? words[0];
}

export function wordPayload(w: Word): PushPayload {
  const a = w.analysis;
  const example = a.examples[0]?.en;
  return {
    title: a.ipa ? `${a.headword}  ${a.ipa}` : a.headword,
    body: [a.meaning_vi, example && `“${example}”`].filter(Boolean).join("\n"),
    url: `/words/${w.id}`,
    // one silent notification that each new word replaces, like a widget on the lock screen
    tag: "word-of-the-moment",
    silent: true,
  };
}

export function rememberWord(s: Settings, wordId: string): string[] {
  return [wordId, ...(s.recentWordIds ?? []).filter((id) => id !== wordId)].slice(0, 20);
}
