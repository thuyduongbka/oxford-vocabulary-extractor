import "server-only";
import { db } from "./db";
import { startOfDayIn } from "./time";
import type { CardKind, CardRow, Settings } from "./types";

const DAY = 86_400_000;
/** Ratings 2-4 (Hard/Good/Easy) mean the learner remembered; 1 (Again) means they forgot. */
const remembered = (rating: number) => rating > 1;
/** A card whose memory lasts three weeks or more counts as solidly learned. */
const MATURE_DAYS = 21;

export type Mastery = "new" | "learning" | "known" | "mature";

export interface Report {
  /** Who the report is about: what the learner chose to show, never the email. */
  learner: { name: string; bio: string; since: string | null; words: number };
  days: number;
  streak: { current: number; best: number; studiedToday: boolean };
  totals: { reviews: number; studyDays: number; accuracy: number | null; wordsAdded: number; cardsStarted: number };
  daily: { date: string; reviews: number; forgot: number; added: number }[];
  /** Words by how well they are known (a word is as known as its weakest card). */
  mastery: Record<Mastery, number>;
  byKind: Record<CardKind, { reviews: number; accuracy: number | null }>;
  hardest: { id: string; phrase: string; meaning_vi: string; lapses: number }[];
  /** Cards due on each of the next 7 days; the first day includes overdue cards. */
  forecast: { date: string; cards: number }[];
}

function cardMastery(c: CardRow): Mastery {
  if (c.state === 0) return "new";
  if (c.state === 2) return c.fsrs.stability >= MATURE_DAYS ? "mature" : "known";
  return "learning"; // learning or relearning
}

export async function buildReport(userId: string, settings: Settings, days: number, now = new Date()): Promise<Report> {
  const tz = settings.timezone;
  const fmt = new Intl.DateTimeFormat("en-CA", { timeZone: tz, year: "numeric", month: "2-digit", day: "2-digit" });
  const dayOf = (iso: string | Date) => fmt.format(new Date(iso));
  const today0 = startOfDayIn(tz, now).getTime();
  // noon of each local day, so a daylight-saving shift never lands on the wrong date
  const dateAt = (offset: number) => fmt.format(new Date(today0 + 12 * 3600_000 + offset * DAY));

  // a year of history for the streaks; the chosen range is a slice of it
  const store = db();
  const [logs, cards, words, user] = await Promise.all([
    store.reviewsSince(userId, new Date(today0 - 365 * DAY)),
    store.listCards(userId),
    store.listWords(userId),
    store.getUser(userId),
  ]);

  // --- streaks (days with at least one review) ---
  const studied = new Set(logs.map((l) => dayOf(l.reviewed_at)));
  const studiedToday = studied.has(dateAt(0));
  let current = 0;
  // a streak is still alive today until the day ends without study
  for (let i = studiedToday ? 0 : -1; studied.has(dateAt(i)); i--) current++;
  let best = 0;
  let run = 0;
  for (let i = -365; i <= 0; i++) {
    run = studied.has(dateAt(i)) ? run + 1 : 0;
    best = Math.max(best, run);
  }

  // --- the chosen range, day by day ---
  const dates = Array.from({ length: days }, (_, k) => dateAt(k - days + 1));
  const daily = new Map(dates.map((d) => [d, { date: d, reviews: 0, forgot: 0, added: 0 }]));
  const kindOf = new Map(cards.map((c) => [c.id, c.kind]));
  const byKind = {
    recognition: { reviews: 0, ok: 0 },
    cloze: { reviews: 0, ok: 0 },
    production: { reviews: 0, ok: 0 },
  } satisfies Record<CardKind, { reviews: number; ok: number }>;
  let reviews = 0;
  let ok = 0;
  const started = new Set<string>();
  for (const l of logs) {
    const d = daily.get(dayOf(l.reviewed_at));
    if (!d) continue;
    d.reviews++;
    reviews++;
    if (remembered(l.rating)) ok++;
    else d.forgot++;
    if (l.prev_state === 0) started.add(l.card_id);
    const kind = kindOf.get(l.card_id);
    if (kind) {
      byKind[kind].reviews++;
      if (remembered(l.rating)) byKind[kind].ok++;
    }
  }
  let wordsAdded = 0;
  for (const w of words) {
    const d = daily.get(dayOf(w.created_at));
    if (d) {
      d.added++;
      wordsAdded++;
    }
  }
  const pct = (part: number, whole: number) => (whole ? Math.round((part / whole) * 100) : null);

  // --- word mastery and the hardest words ---
  const cardsByWord = new Map<string, CardRow[]>();
  for (const c of cards) cardsByWord.set(c.word_id, [...(cardsByWord.get(c.word_id) ?? []), c]);
  const mastery: Record<Mastery, number> = { new: 0, learning: 0, known: 0, mature: 0 };
  const hardest: Report["hardest"] = [];
  for (const w of words) {
    const wc = cardsByWord.get(w.id) ?? [];
    if (wc.length === 0) continue;
    const levels = wc.map(cardMastery);
    // never studied → new; any card not yet in review (new or learning) → learning; else its weakest card
    const level: Mastery = levels.every((m) => m === "new")
      ? "new"
      : levels.some((m) => m === "new" || m === "learning")
        ? "learning"
        : levels.every((m) => m === "mature")
          ? "mature"
          : "known";
    mastery[level]++;
    const lapses = wc.reduce((n, c) => n + (c.fsrs.lapses ?? 0), 0);
    if (lapses > 0) hardest.push({ id: w.id, phrase: w.phrase, meaning_vi: w.analysis.meaning_vi, lapses });
  }
  hardest.sort((a, b) => b.lapses - a.lapses || a.phrase.localeCompare(b.phrase));

  // --- what is coming up (new cards wait for the daily limit, so only started cards count) ---
  const forecast = Array.from({ length: 7 }, (_, i) => ({ date: dateAt(i), cards: 0 }));
  const end = today0 + 7 * DAY;
  for (const c of cards) {
    if (c.state === 0) continue;
    const t = new Date(c.due).getTime();
    if (t >= end) continue;
    const i = Math.max(0, Math.floor((t - today0) / DAY));
    forecast[Math.min(i, 6)].cards++;
  }

  return {
    learner: {
      name: settings.displayName ?? "",
      bio: settings.bio ?? "",
      since: user ? dayOf(user.created_at) : null,
      words: words.length,
    },
    days,
    streak: { current, best, studiedToday },
    totals: { reviews, studyDays: dates.filter((d) => studied.has(d)).length, accuracy: pct(ok, reviews), wordsAdded, cardsStarted: started.size },
    daily: [...daily.values()],
    mastery,
    byKind: Object.fromEntries(
      Object.entries(byKind).map(([k, v]) => [k, { reviews: v.reviews, accuracy: pct(v.ok, v.reviews) }]),
    ) as Report["byKind"],
    hardest: hardest.slice(0, 8),
    forecast,
  };
}
