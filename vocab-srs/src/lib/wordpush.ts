import "server-only";
import { db } from "./db";
import type { PushPayload } from "./push";
import { todayStats } from "./queue";
import { parseTime, TIME_STEP_MIN } from "./time";
import type { CardRow, Settings, Word, WordStyle } from "./types";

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

/** A question that flips to its answer; with a card it can then be rated, which counts as a real review. */
function quizPayload(w: Word, kind: "recognition" | "cloze" | "reverse", card?: CardRow): PushPayload {
  const a = w.analysis;
  const example = a.examples[0];
  const answerBody = [a.meaning_vi, example && `“${example.en}”`].filter(Boolean).join("\n");
  const base = {
    url: card ? `/review?card=${card.id}` : `/words/${w.id}`,
    tag: TAG,
    // Android collapses silent notifications into its "Silent" section, which hides the buttons
    silent: false,
    actions: [{ action: "reveal", title: "Xem đáp án" }],
    cardId: card?.id,
  };
  if (kind === "cloze") {
    return {
      ...base,
      title: "✏️ Điền vào chỗ trống",
      body: `${a.cloze.sentence}\n(${a.cloze.hint_vi})`,
      reveal: { title: `✅ ${a.cloze.answer}`, body: a.cloze.sentence.replace(/_{2,}/, a.cloze.answer) },
    };
  }
  if (kind === "reverse") {
    return {
      ...base,
      title: "🔁 Tiếng Anh là gì?",
      body: a.meaning_vi,
      reveal: { title: `✅ ${a.headword}`, body: example ? `“${example.en}”` : a.meaning_en },
    };
  }
  return {
    ...base,
    title: "❓ Nghĩa là gì?",
    body: a.ipa ? `${a.headword}  ${a.ipa}` : a.headword,
    reveal: { title: `✅ ${a.headword}`, body: answerBody },
  };
}

/** Translate a Vietnamese sentence using the phrase; answered (and AI-graded) in the app. */
function challengePayload(w: Word, card?: CardRow): PushPayload {
  return {
    title: "🗣️ Viết sang tiếng Anh",
    body: `${w.analysis.production.prompt_vi}\n(gợi ý: dùng “${w.analysis.headword}”)`,
    url: card ? `/review?card=${card.id}` : `/words/${w.id}`,
    tag: TAG,
    silent: false,
    actions: [{ action: "open", title: "Trả lời" }],
  };
}

/**
 * Builds the next word notification. Prefers cards that are due for review, so answering from the
 * notification is a real review; otherwise uses a random word from the notebook.
 */
export async function nextWordNotification(
  userId: string,
  s: Settings,
): Promise<{ payload: PushPayload; wordId: string } | null> {
  const styles: WordStyle[] = s.wordStyles.length ? s.wordStyles : ["info"];
  const store = db();

  if (styles.includes("quiz") || styles.includes("challenge")) {
    const stats = await todayStats(userId, s);
    const due = (await store.dueCards(userId, new Date(), 30, stats.newRemaining)).filter((c) =>
      c.kind === "production" ? styles.includes("challenge") : styles.includes("quiz"),
    );
    // with "info" also on, mix in plain word cards some of the time
    if (due.length > 0 && (!styles.includes("info") || Math.random() < 0.7)) {
      const card = pick(due.slice(0, 10));
      const [word] = await store.getWords(userId, [card.word_id]);
      if (word) {
        const payload =
          card.kind === "production"
            ? challengePayload(word, card)
            : quizPayload(word, card.kind === "cloze" ? "cloze" : "recognition", card);
        return { payload, wordId: word.id };
      }
    }
  }

  const words = await store.listWords(userId);
  if (words.length === 0) return null;
  const recent = new Set((s.recentWordIds ?? []).slice(0, Math.max(0, words.length - 1)));
  const word = pick(words.filter((w) => !recent.has(w.id))) ?? words[0];
  const style = pick(styles);
  const payload =
    style === "quiz"
      ? quizPayload(word, pick(["recognition", "reverse", "cloze"] as const))
      : style === "challenge"
        ? challengePayload(word)
        : infoPayload(word);
  return { payload, wordId: word.id };
}

export function rememberWord(s: Settings, wordId: string): string[] {
  return [wordId, ...(s.recentWordIds ?? []).filter((id) => id !== wordId)].slice(0, 20);
}
