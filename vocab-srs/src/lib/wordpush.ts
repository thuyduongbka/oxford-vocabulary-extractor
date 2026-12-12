import "server-only";
import { db } from "./db";
import type { PushPayload } from "./push";
import { parseTime, TIME_STEP_MIN } from "./time";
import type { Settings, Word } from "./types";

const TAG = "word-of-the-moment";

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

const pick = <T>(xs: T[]) => xs[Math.floor(Math.random() * xs.length)];

/** Word + meaning + example. */
function infoPayload(w: Word): PushPayload {
  const a = w.analysis;
  const example = a.examples[0]?.en;
  return {
    title: a.ipa ? `${a.headword}  ${a.ipa}` : a.headword,
    body: [a.meaning_vi, example && `“${example}”`].filter(Boolean).join("\n"),
    url: `/words/${w.id}`,
    tag: TAG,
    silent: true,
  };
}

/** Picks a notebook word not shown recently and builds its notification (word, meaning, example). */
export async function nextWordNotification(
  userId: string,
  s: Settings,
): Promise<{ payload: PushPayload; wordId: string } | null> {
  const words = await db().listWords(userId);
  if (words.length === 0) return null;
  const recent = new Set((s.recentWordIds ?? []).slice(0, Math.max(0, words.length - 1)));
  const word = pick(words.filter((w) => !recent.has(w.id))) ?? words[0];
  return { payload: infoPayload(word), wordId: word.id };
}

export function rememberWord(s: Settings, wordId: string): string[] {
  return [wordId, ...(s.recentWordIds ?? []).filter((id) => id !== wordId)].slice(0, 20);
}
