import "server-only";
import { promises as fs } from "fs";
import path from "path";
import { createClient, type SupabaseClient } from "@supabase/supabase-js";
import {
  DEFAULT_SETTINGS,
  type CardRow,
  type ReviewLogRow,
  type Settings,
  type SharedWord,
  type User,
  type UserWordRow,
  type Word,
} from "./types";

export interface PushSub {
  endpoint: string;
  user_id: string;
  subscription: unknown;
}

export class EmailTakenError extends Error {
  constructor() {
    super("Email này đã có tài khoản. Hãy đăng nhập.");
  }
}
export class AlreadySavedError extends Error {
  constructor() {
    super("Cụm này đã có trong sổ của bạn.");
  }
}

/**
 * Every notebook method is scoped to one user. Analyses (SharedWord) are global: a phrase is
 * analysed and stored once, and each user's notebook only references it.
 */
export interface Store {
  createUser(u: User): Promise<void>;
  findUserByEmail(email: string): Promise<User | null>;
  getUser(id: string): Promise<User | null>;

  getSettings(userId: string): Promise<Settings>;
  saveSettings(userId: string, s: Settings): Promise<void>;

  getSharedWord(wordId: string): Promise<SharedWord | null>;
  findSharedByPhrase(phrase: string): Promise<SharedWord | null>;
  /** Inserts the analysis, or returns the existing one when the phrase is already stored. */
  insertSharedWord(w: SharedWord): Promise<SharedWord>;

  listWords(userId: string): Promise<Word[]>;
  getWord(userId: string, wordId: string): Promise<Word | null>;
  getWords(userId: string, wordIds: string[]): Promise<Word[]>;
  addToNotebook(row: UserWordRow, cards: CardRow[]): Promise<void>;
  /** Removes the phrase from the user's notebook; the shared analysis goes when nobody keeps it. */
  removeFromNotebook(userId: string, wordId: string): Promise<void>;

  listCardsForWord(userId: string, wordId: string): Promise<CardRow[]>;
  getCard(userId: string, id: string): Promise<CardRow | null>;
  /** Cards due at `now`. `newLimit` caps how many New (state 0) cards are returned. */
  dueCards(userId: string, now: Date, reviewLimit: number, newLimit: number): Promise<CardRow[]>;
  countDue(userId: string, now: Date): Promise<{ review: number; new: number }>;
  updateCard(card: CardRow): Promise<void>;

  addReviewLog(log: ReviewLogRow): Promise<void>;
  reviewsSince(userId: string, since: Date): Promise<ReviewLogRow[]>;

  /** All devices, or only one user's when `userId` is given. */
  listPushSubs(userId?: string): Promise<PushSub[]>;
  addPushSub(sub: PushSub): Promise<void>;
  removePushSub(endpoint: string): Promise<void>;

  /** Data saved by the single-user version, before accounts existed, that no account owns yet. */
  hasLegacyData(): Promise<boolean>;
  /** Gives all of it to this user; returns how many words. */
  claimLegacyData(userId: string): Promise<number>;
}

function mergeSettings(data: Partial<Settings> | null | undefined): Settings {
  return {
    ...DEFAULT_SETTINGS,
    ...(data ?? {}),
    keys: { ...(data?.keys ?? {}) },
    models: { ...DEFAULT_SETTINGS.models, ...(data?.models ?? {}) },
  };
}

export function phraseKey(phrase: string) {
  return phrase.trim().toLowerCase();
}

/** The shared analysis seen through one user's notebook entry. */
function toView(uw: UserWordRow, sw: Pick<SharedWord, "id" | "phrase" | "analysis">): Word {
  return {
    id: sw.id,
    phrase: sw.phrase,
    // context_meaning_vi explains *this user's* sentence, so it lives with the user's entry
    analysis: { ...sw.analysis, context_meaning_vi: uw.context_meaning_vi ?? "" },
    context: uw.context,
    source_url: uw.source_url,
    created_at: uw.created_at,
  };
}

// ---------------------------------------------------------------------------
// Supabase (production)
// ---------------------------------------------------------------------------

type UserWordJoin = UserWordRow & { words: Pick<SharedWord, "id" | "phrase" | "analysis"> | null };
const USER_WORD_SELECT = "*, words(id, phrase, analysis)";
const SHARED_SELECT = "id, phrase, analysis, created_by, created_at";

class SupabaseStore implements Store {
  constructor(private sb: SupabaseClient) {}

  private check<T>(res: { data: T; error: { message: string } | null }): T {
    if (res.error) throw new Error(`Supabase: ${res.error.message}`);
    return res.data;
  }
  private views(rows: UserWordJoin[]): Word[] {
    return rows.filter((r) => r.words).map((r) => toView(r, r.words!));
  }

  async createUser(u: User) {
    const res = await this.sb.from("users").insert(u);
    if (res.error?.code === "23505") throw new EmailTakenError();
    this.check(res);
  }
  async findUserByEmail(email: string) {
    return this.check(await this.sb.from("users").select("*").eq("email", email).maybeSingle()) as User | null;
  }
  async getUser(id: string) {
    return this.check(await this.sb.from("users").select("*").eq("id", id).maybeSingle()) as User | null;
  }

  async getSettings(userId: string) {
    const row = this.check(
      await this.sb.from("user_settings").select("data").eq("user_id", userId).maybeSingle(),
    ) as { data: Partial<Settings> } | null;
    return mergeSettings(row?.data);
  }
  async saveSettings(userId: string, s: Settings) {
    this.check(await this.sb.from("user_settings").upsert({ user_id: userId, data: s }));
  }

  async getSharedWord(wordId: string) {
    return this.check(
      await this.sb.from("words").select(SHARED_SELECT).eq("id", wordId).maybeSingle(),
    ) as SharedWord | null;
  }
  async findSharedByPhrase(phrase: string) {
    return this.check(
      await this.sb.from("words").select(SHARED_SELECT).eq("phrase_key", phraseKey(phrase)).maybeSingle(),
    ) as SharedWord | null;
  }
  async insertSharedWord(w: SharedWord) {
    const res = await this.sb.from("words").insert(w);
    if (res.error?.code === "23505") {
      // someone saved the same phrase a moment ago: use theirs
      const existing = await this.findSharedByPhrase(w.phrase);
      if (existing) return existing;
    }
    this.check(res);
    return w;
  }

  async listWords(userId: string) {
    return this.views(
      this.check(
        await this.sb.from("user_words").select(USER_WORD_SELECT).eq("user_id", userId)
          .order("created_at", { ascending: false }),
      ) as UserWordJoin[],
    );
  }
  async getWord(userId: string, wordId: string) {
    const row = this.check(
      await this.sb.from("user_words").select(USER_WORD_SELECT).eq("user_id", userId).eq("word_id", wordId)
        .maybeSingle(),
    ) as UserWordJoin | null;
    return row ? (this.views([row])[0] ?? null) : null;
  }
  async getWords(userId: string, wordIds: string[]) {
    if (wordIds.length === 0) return [];
    return this.views(
      this.check(
        await this.sb.from("user_words").select(USER_WORD_SELECT).eq("user_id", userId).in("word_id", wordIds),
      ) as UserWordJoin[],
    );
  }
  async addToNotebook(row: UserWordRow, cards: CardRow[]) {
    const res = await this.sb.from("user_words").insert(row);
    if (res.error?.code === "23505") throw new AlreadySavedError();
    this.check(res);
    const c = await this.sb.from("cards").insert(cards);
    if (c.error) {
      await this.sb.from("user_words").delete().eq("id", row.id);
      throw new Error(`Supabase: ${c.error.message}`);
    }
  }
  async removeFromNotebook(userId: string, wordId: string) {
    // review_logs go with their cards (on delete cascade)
    this.check(await this.sb.from("cards").delete().eq("user_id", userId).eq("word_id", wordId));
    this.check(await this.sb.from("user_words").delete().eq("user_id", userId).eq("word_id", wordId));
    const left = await this.sb.from("user_words").select("id", { count: "exact", head: true }).eq("word_id", wordId);
    if (!left.error && left.count === 0) {
      await this.sb.from("words").delete().eq("id", wordId);
    }
  }

  async listCardsForWord(userId: string, wordId: string) {
    return this.check(
      await this.sb.from("cards").select("*").eq("user_id", userId).eq("word_id", wordId),
    ) as CardRow[];
  }
  async getCard(userId: string, id: string) {
    return this.check(
      await this.sb.from("cards").select("*").eq("user_id", userId).eq("id", id).maybeSingle(),
    ) as CardRow | null;
  }
  async dueCards(userId: string, now: Date, reviewLimit: number, newLimit: number) {
    const iso = now.toISOString();
    const [reviews, fresh] = await Promise.all([
      this.sb.from("cards").select("*").eq("user_id", userId).neq("state", 0).lte("due", iso)
        .order("due", { ascending: true }).limit(reviewLimit),
      newLimit > 0
        ? this.sb.from("cards").select("*").eq("user_id", userId).eq("state", 0).lte("due", iso)
            .order("due", { ascending: true }).limit(newLimit)
        : Promise.resolve({ data: [], error: null }),
    ]);
    return [...(this.check(reviews) as CardRow[]), ...(this.check(fresh) as CardRow[])];
  }
  async countDue(userId: string, now: Date) {
    const iso = now.toISOString();
    const [r, n] = await Promise.all([
      this.sb.from("cards").select("id", { count: "exact", head: true }).eq("user_id", userId).neq("state", 0)
        .lte("due", iso),
      this.sb.from("cards").select("id", { count: "exact", head: true }).eq("user_id", userId).eq("state", 0)
        .lte("due", iso),
    ]);
    if (r.error) throw new Error(r.error.message);
    if (n.error) throw new Error(n.error.message);
    return { review: r.count ?? 0, new: n.count ?? 0 };
  }
  async updateCard(card: CardRow) {
    this.check(
      await this.sb.from("cards").update({ fsrs: card.fsrs, due: card.due, state: card.state })
        .eq("id", card.id).eq("user_id", card.user_id),
    );
  }

  async addReviewLog(log: ReviewLogRow) {
    this.check(await this.sb.from("review_logs").insert(log));
  }
  async reviewsSince(userId: string, since: Date) {
    return this.check(
      await this.sb.from("review_logs").select("user_id,card_id,rating,prev_state,reviewed_at")
        .eq("user_id", userId).gte("reviewed_at", since.toISOString()),
    ) as ReviewLogRow[];
  }

  async listPushSubs(userId?: string) {
    let q = this.sb.from("push_subscriptions").select("endpoint,user_id,subscription");
    if (userId) q = q.eq("user_id", userId);
    return this.check(await q) as PushSub[];
  }
  async addPushSub(sub: PushSub) {
    this.check(await this.sb.from("push_subscriptions").upsert(sub));
  }
  async removePushSub(endpoint: string) {
    this.check(await this.sb.from("push_subscriptions").delete().eq("endpoint", endpoint));
  }

  async hasLegacyData() {
    const r = await this.sb.from("cards").select("id", { count: "exact", head: true }).is("user_id", null);
    return !r.error && (r.count ?? 0) > 0;
  }
  async claimLegacyData(userId: string) {
    return this.check(await this.sb.rpc("claim_legacy_data_for_user", { uid: userId })) as number;
  }
}

// ---------------------------------------------------------------------------
// Local JSON file (development without Supabase)
// ---------------------------------------------------------------------------

interface LocalData {
  users: User[];
  settings: Record<string, Partial<Settings>>;
  shared: SharedWord[];
  userWords: UserWordRow[];
  cards: CardRow[];
  logs: ReviewLogRow[];
  push: PushSub[];
}

class LocalStore implements Store {
  private file = path.join(process.cwd(), ".data", "db-v2.json");
  private queue: Promise<unknown> = Promise.resolve();

  private async read(): Promise<LocalData> {
    try {
      return JSON.parse(await fs.readFile(this.file, "utf8")) as LocalData;
    } catch {
      return { users: [], settings: {}, shared: [], userWords: [], cards: [], logs: [], push: [] };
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
  private views(d: LocalData, rows: UserWordRow[]): Word[] {
    const byId = new Map(d.shared.map((w) => [w.id, w]));
    return rows.filter((r) => byId.has(r.word_id)).map((r) => toView(r, byId.get(r.word_id)!));
  }

  async createUser(u: User) {
    await this.mutate((d) => {
      if (d.users.some((x) => x.email === u.email)) throw new EmailTakenError();
      d.users.push(u);
    });
  }
  async findUserByEmail(email: string) {
    return (await this.read()).users.find((u) => u.email === email) ?? null;
  }
  async getUser(id: string) {
    return (await this.read()).users.find((u) => u.id === id) ?? null;
  }

  async getSettings(userId: string) {
    return mergeSettings((await this.read()).settings[userId]);
  }
  async saveSettings(userId: string, s: Settings) {
    await this.mutate((d) => { d.settings[userId] = s; });
  }

  async getSharedWord(wordId: string) {
    return (await this.read()).shared.find((w) => w.id === wordId) ?? null;
  }
  async findSharedByPhrase(phrase: string) {
    const k = phraseKey(phrase);
    return (await this.read()).shared.find((w) => phraseKey(w.phrase) === k) ?? null;
  }
  async insertSharedWord(w: SharedWord) {
    return this.mutate((d) => {
      const existing = d.shared.find((x) => phraseKey(x.phrase) === phraseKey(w.phrase));
      if (existing) return existing;
      d.shared.push(w);
      return w;
    });
  }

  async listWords(userId: string) {
    const d = await this.read();
    const rows = d.userWords
      .filter((r) => r.user_id === userId)
      .sort((a, b) => b.created_at.localeCompare(a.created_at));
    return this.views(d, rows);
  }
  async getWord(userId: string, wordId: string) {
    const d = await this.read();
    const row = d.userWords.find((r) => r.user_id === userId && r.word_id === wordId);
    return row ? (this.views(d, [row])[0] ?? null) : null;
  }
  async getWords(userId: string, wordIds: string[]) {
    const d = await this.read();
    const set = new Set(wordIds);
    return this.views(d, d.userWords.filter((r) => r.user_id === userId && set.has(r.word_id)));
  }
  async addToNotebook(row: UserWordRow, cards: CardRow[]) {
    await this.mutate((d) => {
      if (d.userWords.some((r) => r.user_id === row.user_id && r.word_id === row.word_id)) {
        throw new AlreadySavedError();
      }
      d.userWords.push(row);
      d.cards.push(...cards);
    });
  }
  async removeFromNotebook(userId: string, wordId: string) {
    await this.mutate((d) => {
      const mine = (c: CardRow) => c.user_id === userId && c.word_id === wordId;
      const cardIds = new Set(d.cards.filter(mine).map((c) => c.id));
      d.cards = d.cards.filter((c) => !mine(c));
      d.logs = d.logs.filter((l) => !cardIds.has(l.card_id));
      d.userWords = d.userWords.filter((r) => !(r.user_id === userId && r.word_id === wordId));
      if (!d.userWords.some((r) => r.word_id === wordId)) d.shared = d.shared.filter((w) => w.id !== wordId);
    });
  }

  async listCardsForWord(userId: string, wordId: string) {
    return (await this.read()).cards.filter((c) => c.user_id === userId && c.word_id === wordId);
  }
  async getCard(userId: string, id: string) {
    return (await this.read()).cards.find((c) => c.user_id === userId && c.id === id) ?? null;
  }
  async dueCards(userId: string, now: Date, reviewLimit: number, newLimit: number) {
    const iso = now.toISOString();
    const due = (await this.read()).cards
      .filter((c) => c.user_id === userId && c.due <= iso)
      .sort((a, b) => a.due.localeCompare(b.due));
    return [
      ...due.filter((c) => c.state !== 0).slice(0, reviewLimit),
      ...due.filter((c) => c.state === 0).slice(0, Math.max(0, newLimit)),
    ];
  }
  async countDue(userId: string, now: Date) {
    const iso = now.toISOString();
    const due = (await this.read()).cards.filter((c) => c.user_id === userId && c.due <= iso);
    return { review: due.filter((c) => c.state !== 0).length, new: due.filter((c) => c.state === 0).length };
  }
  async updateCard(card: CardRow) {
    await this.mutate((d) => {
      const i = d.cards.findIndex((c) => c.id === card.id && c.user_id === card.user_id);
      if (i >= 0) d.cards[i] = card;
    });
  }

  async addReviewLog(log: ReviewLogRow) {
    await this.mutate((d) => { d.logs.push(log); });
  }
  async reviewsSince(userId: string, since: Date) {
    const iso = since.toISOString();
    return (await this.read()).logs.filter((l) => l.user_id === userId && l.reviewed_at >= iso);
  }

  async listPushSubs(userId?: string) {
    const all = (await this.read()).push;
    return userId ? all.filter((p) => p.user_id === userId) : all;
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

  // the local file format never had ownerless data
  async hasLegacyData() {
    return false;
  }
  async claimLegacyData() {
    return 0;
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
