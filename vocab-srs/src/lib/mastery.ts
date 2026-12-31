import type { CardRow } from "./types";

/** A card whose memory lasts three weeks or more counts as solidly learned. */
const MATURE_DAYS = 21;

export type Mastery = "new" | "learning" | "known" | "mature";

/** The levels from weakest to strongest, with their names and colors (report chart, word list). */
export const MASTERY: { id: Mastery; label: string; color: string; hint: string }[] = [
  { id: "new", label: "Chưa học", color: "#e0e7ff", hint: "chưa ôn thẻ nào" },
  { id: "learning", label: "Đang học", color: "#a5b4fc", hint: "còn thẻ mới hoặc vừa quên" },
  { id: "known", label: "Đã nhớ", color: "#6366f1", hint: "mọi thẻ đã vào lịch ôn" },
  { id: "mature", label: "Thuộc lâu", color: "#3730a3", hint: "nhớ được từ 3 tuần trở lên" },
];

function cardMastery(c: CardRow): Mastery {
  if (c.state === 0) return "new";
  if (c.state === 2) return c.fsrs.stability >= MATURE_DAYS ? "mature" : "known";
  return "learning"; // learning or relearning
}

/**
 * How well a word is known, from its cards: never studied → new; any card not yet in review
 * (new or learning) → learning; otherwise its weakest card.
 */
export function wordMastery(cards: CardRow[]): Mastery {
  const levels = cards.map(cardMastery);
  if (levels.every((m) => m === "new")) return "new";
  if (levels.some((m) => m === "new" || m === "learning")) return "learning";
  return levels.every((m) => m === "mature") ? "mature" : "known";
}

/** Cards grouped by word id. */
export function cardsByWord(cards: CardRow[]) {
  const out = new Map<string, CardRow[]>();
  for (const c of cards) {
    const list = out.get(c.word_id);
    if (list) list.push(c);
    else out.set(c.word_id, [c]);
  }
  return out;
}
