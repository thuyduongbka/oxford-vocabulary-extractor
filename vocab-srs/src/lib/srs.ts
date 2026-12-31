import {
  createEmptyCard,
  fsrs,
  generatorParameters,
  Rating,
  type Card,
  type Grade,
} from "ts-fsrs";
import type { CardKind, CardRow, FsrsState } from "./types";

const scheduler = fsrs(generatorParameters({ enable_fuzz: true, request_retention: 0.9 }));

export function toFsrsState(c: Card): FsrsState {
  return {
    due: c.due.toISOString(),
    stability: c.stability,
    difficulty: c.difficulty,
    elapsed_days: c.elapsed_days,
    scheduled_days: c.scheduled_days,
    learning_steps: c.learning_steps,
    reps: c.reps,
    lapses: c.lapses,
    state: c.state,
    last_review: c.last_review ? c.last_review.toISOString() : null,
  };
}

export function fromFsrsState(s: FsrsState): Card {
  return {
    ...s,
    due: new Date(s.due),
    last_review: s.last_review ? new Date(s.last_review) : undefined,
  } as Card;
}

/**
 * Each saved phrase becomes one card per type. The harder types are released later
 * so you don't meet the same phrase several times on the first day.
 */
export const KIND_DELAY_DAYS: Record<CardKind, number> = { recognition: 0, recall: 2, listen: 1, cloze: 1, dictation: 2, order: 3 };

/** `kinds`: only these types (to add a new type to an older word); `now`: when the word was saved. */
export function newCardsForWord(
  userId: string,
  wordId: string,
  now = new Date(),
  kinds = Object.keys(KIND_DELAY_DAYS) as CardKind[],
): CardRow[] {
  return kinds.map((kind) => {
    const due = new Date(now.getTime() + KIND_DELAY_DAYS[kind] * 86_400_000);
    const c = createEmptyCard(due);
    return {
      id: crypto.randomUUID(),
      user_id: userId,
      word_id: wordId,
      kind,
      fsrs: toFsrsState(c),
      due: c.due.toISOString(),
      state: c.state,
      created_at: now.toISOString(),
    };
  });
}

export const GRADES: Grade[] = [Rating.Again, Rating.Hard, Rating.Good, Rating.Easy];

export function applyReview(row: CardRow, rating: Grade, now = new Date()): CardRow {
  const { card } = scheduler.next(fromFsrsState(row.fsrs), now, rating);
  return { ...row, fsrs: toFsrsState(card), due: card.due.toISOString(), state: card.state };
}

/** Next due date for each rating, for showing "10 phút / 1 ngày / 4 ngày" on the buttons. */
export function previewIntervals(row: CardRow, now = new Date()): Record<number, string> {
  const preview = scheduler.repeat(fromFsrsState(row.fsrs), now);
  const out: Record<number, string> = {};
  for (const g of GRADES) out[g] = humanInterval(preview[g].card.due.getTime() - now.getTime());
  return out;
}

export function humanInterval(ms: number): string {
  const min = Math.max(1, Math.round(ms / 60_000));
  if (min < 60) return `${min} phút`;
  const h = Math.round(min / 60);
  if (h < 24) return `${h} giờ`;
  const d = Math.round(h / 24);
  if (d < 31) return `${d} ngày`;
  const mo = Math.round(d / 30);
  if (mo < 12) return `${mo} tháng`;
  return `${(d / 365).toFixed(1)} năm`;
}
