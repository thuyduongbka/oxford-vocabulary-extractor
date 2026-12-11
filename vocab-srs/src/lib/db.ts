import "server-only";
import { promises as fs } from "fs";
import path from "path";
import { createClient, type SupabaseClient } from "@supabase/supabase-js";
import {
  DEFAULT_SETTINGS,
  type CardRow,
  type ReviewLogRow,
  type Settings,
  type Word,
} from "./types";

export interface PushSub {
  endpoint: string;
  subscription: unknown;
}

export interface Store {
  getSettings(): Promise<Settings>;
  saveSettings(s: Settings): Promise<void>;

  listWords(): Promise<Word[]>;
  getWord(id: string): Promise<Word | null>;
  getWords(ids: string[]): Promise<Word[]>;
  findWordByPhrase(phrase: string): Promise<Word | null>;
  insertWord(word: Word, cards: CardRow[]): Promise<void>;
  deleteWord(id: string): Promise<void>;

  listCardsForWord(wordId: string): Promise<CardRow[]>;
  getCard(id: string): Promise<CardRow | null>;
  /** Cards due at `now`. `newLimit` caps how many New (state 0) cards are returned. */
  dueCards(now: Date, reviewLimit: number, newLimit: number): Promise<CardRow[]>;
  countDue(now: Date): Promise<{ review: number; new: number }>;
  updateCard(card: CardRow): Promise<void>;

  addReviewLog(log: ReviewLogRow): Promise<void>;
  reviewsSince(since: Date): Promise<ReviewLogRow[]>;

  listPushSubs(): Promise<PushSub[]>;
  addPushSub(sub: PushSub): Promise<void>;
  removePushSub(endpoint: string): Promise<void>;
}

function mergeSettings(data: Partial<Settings> | null | undefined): Settings {
  return {
    ...DEFAULT_SETTINGS,
    ...(data ?? {}),
    keys: { ...(data?.keys ?? {}) },
    models: { ...DEFAULT_SETTINGS.models, ...(data?.models ?? {}) },
  };
}

// ---------------------------------------------------------------------------
// Supabase (production)
// ---------------------------------------------------------------------------

class SupabaseStore implements Store {
  constructor(private sb: SupabaseClient) {}

  private check<T>(res: { data: T; error: { message: string } | null }): T {
    if (res.error) throw new Error(`Supabase: ${res.error.message}`);
    return res.data;
  }

  async getSettings() {
    const data = this.check(
      await this.sb.from("settings").select("data").eq("id", 1).maybeSingle(),
    );
    return mergeSettings((data?.data as Partial<Settings>) ?? null);
  }
  async saveSettings(s: Settings) {
    this.check(await this.sb.from("settings").upsert({ id: 1, data: s }));
  }

  async listWords() {
    return this.check(
      await this.sb.from("words").select("*").order("created_at", { ascending: false }),
    ) as Word[];
  }
  async getWord(id: string) {
    return this.check(await this.sb.from("words").select("*").eq("id", id).maybeSingle()) as Word | null;
  }
  async getWords(ids: string[]) {
    if (ids.length === 0) return [];
    return this.check(await this.sb.from("words").select("*").in("id", ids)) as Word[];
  }
  async findWordByPhrase(phrase: string) {
    const rows = this.check(
      await this.sb.from("words").select("*").ilike("phrase", phrase.trim()).limit(1),
    ) as Word[];
    return rows[0] ?? null;
  }
  async insertWord(word: Word, cards: CardRow[]) {
    this.check(await this.sb.from("words").insert(word));
    const res = await this.sb.from("cards").insert(cards);
    if (res.error) {
      await this.sb.from("words").delete().eq("id", word.id);
      throw new Error(`Supabase: ${res.error.message}`);
    }
  }
  async deleteWord(id: string) {
    this.check(await this.sb.from("words").delete().eq("id", id));
  }

  async listCardsForWord(wordId: string) {
    return this.check(await this.sb.from("cards").select("*").eq("word_id", wordId)) as CardRow[];
  }
  async getCard(id: string) {
    return this.check(await this.sb.from("cards").select("*").eq("id", id).maybeSingle()) as CardRow | null;
  }
  async dueCards(now: Date, reviewLimit: number, newLimit: number) {
    const iso = now.toISOString();
    const [reviews, fresh] = await Promise.all([
      this.sb.from("cards").select("*").neq("state", 0).lte("due", iso)
        .order("due", { ascending: true }).limit(reviewLimit),
      newLimit > 0
        ? this.sb.from("cards").select("*").eq("state", 0).lte("due", iso)
            .order("due", { ascending: true }).limit(newLimit)
        : Promise.resolve({ data: [], error: null }),
    ]);
    return [...(this.check(reviews) as CardRow[]), ...(this.check(fresh) as CardRow[])];
  }
  async countDue(now: Date) {
    const iso = now.toISOString();
    const [r, n] = await Promise.all([
      this.sb.from("cards").select("id", { count: "exact", head: true }).neq("state", 0).lte("due", iso),
      this.sb.from("cards").select("id", { count: "exact", head: true }).eq("state", 0).lte("due", iso),
    ]);
    if (r.error) throw new Error(r.error.message);
    if (n.error) throw new Error(n.error.message);
    return { review: r.count ?? 0, new: n.count ?? 0 };
  }
  async updateCard(card: CardRow) {
    this.check(
      await this.sb.from("cards").update({ fsrs: card.fsrs, due: card.due, state: card.state }).eq("id", card.id),
    );
  }

  async addReviewLog(log: ReviewLogRow) {
    this.check(await this.sb.from("review_logs").insert(log));
  }
  async reviewsSince(since: Date) {
    return this.check(
      await this.sb.from("review_logs").select("card_id,rating,prev_state,reviewed_at").gte("reviewed_at", since.toISOString()),
    ) as ReviewLogRow[];
  }

  async listPushSubs() {
    return this.check(await this.sb.from("push_subscriptions").select("endpoint,subscription")) as PushSub[];
  }
  async addPushSub(sub: PushSub) {
    this.check(await this.sb.from("push_subscriptions").upsert(sub));
  }
  async removePushSub(endpoint: string) {
    this.check(await this.sb.from("push_subscriptions").delete().eq("endpoint", endpoint));
  }
}

// ---------------------------------------------------------------------------
// Local JSON file (development without Supabase)
// ---------------------------------------------------------------------------

interface LocalData {
  settings: Partial<Settings> | null;
  words: Word[];
  cards: CardRow[];
  logs: ReviewLogRow[];
  push: PushSub[];
}

class LocalStore implements Store {
  private file = path.join(process.cwd(), ".data", "db.json");
  private queue: Promise<unknown> = Promise.resolve();

  private async read(): Promise<LocalData> {
    try {
      return JSON.parse(await fs.readFile(this.file, "utf8")) as LocalData;
    } catch {
      return { settings: null, words: [], cards: [], logs: [], push: [] };
    }
  }
  private async write(d: LocalData) {
    await fs.mkdir(path.dirname(this.file), { recursive: true });
    await fs.writeFile(this.file, JSON.stringify(d, null, 1));
  }
  /** Serialize read-modify-write cycles so concurrent requests don't clobber each other. */
  private mutate<T>(fn: (d: LocalData) => T): Promise<T> {
    const run = this.queue.then(async () => {
      const d = await this.read();
      const out = fn(d);
      await this.write(d);
      return out;
    });
    this.queue = run.catch(() => undefined);
    return run;
  }

  async getSettings() {
    return mergeSettings((await this.read()).settings);
  }
  async saveSettings(s: Settings) {
    await this.mutate((d) => { d.settings = s; });
  }

  async listWords() {
    return (await this.read()).words.slice().sort((a, b) => b.created_at.localeCompare(a.created_at));
  }
  async getWord(id: string) {
    return (await this.read()).words.find((w) => w.id === id) ?? null;
  }
  async getWords(ids: string[]) {
    const set = new Set(ids);
    return (await this.read()).words.filter((w) => set.has(w.id));
  }
  async findWordByPhrase(phrase: string) {
    const p = phrase.trim().toLowerCase();
    return (await this.read()).words.find((w) => w.phrase.trim().toLowerCase() === p) ?? null;
  }
  async insertWord(word: Word, cards: CardRow[]) {
    await this.mutate((d) => { d.words.push(word); d.cards.push(...cards); });
  }
  async deleteWord(id: string) {
    await this.mutate((d) => {
      const cardIds = new Set(d.cards.filter((c) => c.word_id === id).map((c) => c.id));
      d.words = d.words.filter((w) => w.id !== id);
      d.cards = d.cards.filter((c) => c.word_id !== id);
      d.logs = d.logs.filter((l) => !cardIds.has(l.card_id));
    });
  }

  async listCardsForWord(wordId: string) {
    return (await this.read()).cards.filter((c) => c.word_id === wordId);
  }
  async getCard(id: string) {
    return (await this.read()).cards.find((c) => c.id === id) ?? null;
  }
  async dueCards(now: Date, reviewLimit: number, newLimit: number) {
    const iso = now.toISOString();
    const due = (await this.read()).cards
      .filter((c) => c.due <= iso)
      .sort((a, b) => a.due.localeCompare(b.due));
    return [
      ...due.filter((c) => c.state !== 0).slice(0, reviewLimit),
      ...due.filter((c) => c.state === 0).slice(0, Math.max(0, newLimit)),
    ];
  }
  async countDue(now: Date) {
    const iso = now.toISOString();
    const due = (await this.read()).cards.filter((c) => c.due <= iso);
    return { review: due.filter((c) => c.state !== 0).length, new: due.filter((c) => c.state === 0).length };
  }
  async updateCard(card: CardRow) {
    await this.mutate((d) => {
      const i = d.cards.findIndex((c) => c.id === card.id);
      if (i >= 0) d.cards[i] = card;
    });
  }

  async addReviewLog(log: ReviewLogRow) {
    await this.mutate((d) => { d.logs.push(log); });
  }
  async reviewsSince(since: Date) {
    const iso = since.toISOString();
    return (await this.read()).logs.filter((l) => l.reviewed_at >= iso);
  }

  async listPushSubs() {
    return (await this.read()).push;
  }
  async addPushSub(sub: PushSub) {
    await this.mutate((d) => {
      d.push = d.push.filter((p) => p.endpoint !== sub.endpoint);
      d.push.push(sub);
    });
  }
  async removePushSub(endpoint: string) {
    await this.mutate((d) => { d.push = d.push.filter((p) => p.endpoint !== endpoint); });
  }
}

let store: Store | null = null;

export function usingSupabase() {
  return Boolean(process.env.SUPABASE_URL && process.env.SUPABASE_SERVICE_ROLE_KEY);
}

export function db(): Store {
  if (store) return store;
  if (usingSupabase()) {
    store = new SupabaseStore(
      createClient(process.env.SUPABASE_URL!, process.env.SUPABASE_SERVICE_ROLE_KEY!, {
        auth: { persistSession: false },
      }),
    );
  } else {
    if (process.env.VERCEL) {
      throw new Error("Chưa cấu hình SUPABASE_URL / SUPABASE_SERVICE_ROLE_KEY trên Vercel.");
    }
    store = new LocalStore();
  }
  return store;
}
