import "server-only";
import { promises as fs } from "fs";
import path from "path";
import { createClient, type SupabaseClient } from "@supabase/supabase-js";
import {
  DEFAULT_SETTINGS,
  type AiKey,
  type CardRow,
  type Deck,
  type DeckWordRow,
  type Provider,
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
export class DeckNameTakenError extends Error {
  constructor() {
    super("Đã có bộ thẻ trùng tên.");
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
  getSharedWords(wordIds: string[]): Promise<SharedWord[]>;
  findSharedByPhrase(phrase: string): Promise<SharedWord | null>;
  /** Inserts the analysis, or returns the existing one when the phrase is already stored. */
  insertSharedWord(w: SharedWord): Promise<SharedWord>;

  listWords(userId: string): Promise<Word[]>;
  getWord(userId: string, wordId: string): Promise<Word | null>;
  getWords(userId: string, wordIds: string[]): Promise<Word[]>;
  addToNotebook(row: UserWordRow, cards: CardRow[]): Promise<void>;
  /** Adds many at once; callers pass only words not yet in the notebook. */
  addManyToNotebook(rows: UserWordRow[], cards: CardRow[]): Promise<void>;
  /** Removes the phrase from the user's notebook; the shared analysis goes when nobody keeps it. */
  removeFromNotebook(userId: string, wordId: string): Promise<void>;

  listCardsForWord(userId: string, wordId: string): Promise<CardRow[]>;
  /** New cards for words already in the notebook (a card type added later); a type the word already has is skipped. */
  addCards(cards: CardRow[]): Promise<void>;
  getCard(userId: string, id: string): Promise<CardRow | null>;
  /** Cards due at `now`, optionally only for some words. `newLimit` caps New (state 0) cards. */
  dueCards(userId: string, now: Date, reviewLimit: number, newLimit: number, wordIds?: string[]): Promise<CardRow[]>;
  countDue(userId: string, now: Date, wordIds?: string[]): Promise<{ review: number; new: number }>;
  /** word_id of every due card (repeats when a word has several), for per-deck counts. */
  dueWordIds(userId: string, now: Date): Promise<string[]>;
  updateCard(card: CardRow): Promise<void>;

  addReviewLog(log: ReviewLogRow): Promise<void>;
  reviewsSince(userId: string, since: Date): Promise<ReviewLogRow[]>;
  /** Every card of the user (for the study report). */
  listCards(userId: string): Promise<CardRow[]>;

  listDecks(userId: string): Promise<Deck[]>;
  getDeck(id: string): Promise<Deck | null>;
  /** Creates the deck, or returns the user's existing deck with the same name (case-insensitive). */
  createDeck(deck: Deck): Promise<Deck>;
  renameDeck(userId: string, id: string, name: string): Promise<void>;
  /** Sub-decks of a deleted deck move up to the top level. */
  deleteDeck(userId: string, id: string): Promise<void>;
  /** Puts the deck inside `parentId`, or at the top level when null. Callers check for loops. */
  setDeckParent(userId: string, id: string, parentId: string | null): Promise<void>;
  /** Every (deck, word) pair in this user's decks. */
  listDeckWords(userId: string): Promise<DeckWordRow[]>;
  deckWordIds(deckId: string): Promise<string[]>;
  addToDeck(rows: DeckWordRow[]): Promise<void>;
  removeFromDeck(userId: string, deckId: string, wordIds: string[]): Promise<void>;

  /** The token of the user's shared report link, or null when sharing is off. */
  getReportShare(userId: string): Promise<string | null>;
  /** Replaces the user's report link with `token`, or turns sharing off when it is null. */
  setReportShare(userId: string, token: string | null): Promise<void>;
  /** Whose report a shared link shows. */
  reportShareUser(token: string): Promise<string | null>;

  /** All devices, or only one user's when `userId` is given. */
  listPushSubs(userId?: string): Promise<PushSub[]>;
  addPushSub(sub: PushSub): Promise<void>;
  removePushSub(endpoint: string): Promise<void>;
}

/** Settings saved before multiple keys: one key per provider plus the chosen provider. */
interface LegacyAi {
  provider?: Provider;
  keys?: Partial<Record<Provider, string>>;
  models?: Partial<Record<Provider, string>>;
}

const LEGACY_DEFAULT_MODEL: Partial<Record<Provider, string>> ={ anthropic: "claude-opus-5-5", openai: "", gemini: "" };

function legacyAiKeys({ provider, keys = {}, models = {} }: LegacyAi): AiKey[] {
  const order: Provider[] = ["anthropic", "openai", "gemini"];
  // the provider that was in use goes first
  if (provider) order.sort((a, b) => Number(b === provider) - Number(a === provider));
  return order
    .filter((p) => keys[p])
    .map((p) => ({ id: `legacy-${p}`, provider: p, key: keys[p]!, model: models[p] || LEGACY_DEFAULT_MODEL[p] || "" }));
}

function mergeSettings(
  data: (Partial<Settings> & LegacyAi & { notifyHours?: number[]; wordStyles?: unknown }) | null | undefined,
): Settings {
  const { notifyHours, provider, keys, models, ...rest } = data ?? {};
  // word notifications used to come in quiz and write-it styles too; that choice is gone
  delete rest.wordStyles;
  return {
    ...DEFAULT_SETTINGS,
    ...rest,
    // settings saved before reminder times had minutes stored whole hours
    notifyTimes:
      rest.notifyTimes ??
      (notifyHours ? notifyHours.map((h) => `${String(h).padStart(2, "0")}:00`) : DEFAULT_SETTINGS.notifyTimes),
    aiKeys: rest.aiKeys ?? legacyAiKeys({ provider, keys, models }),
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
  async getSharedWords(wordIds: string[]) {
    if (wordIds.length === 0) return [];
    return this.check(await this.sb.from("words").select(SHARED_SELECT).in("id", wordIds)) as SharedWord[];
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
  async addManyToNotebook(rows: UserWordRow[], cards: CardRow[]) {
    if (rows.length === 0) return;
    this.check(await this.sb.from("user_words").insert(rows));
    const c = await this.sb.from("cards").insert(cards);
    if (c.error) {
      await this.sb.from("user_words").delete().in("id", rows.map((r) => r.id));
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

  async addCards(cards: CardRow[]) {
    // a card the word already has (another request added it first) is skipped
    for (let i = 0; i < cards.length; i += 500) {
      this.check(
        await this.sb
          .from("cards")
          .upsert(cards.slice(i, i + 500), { onConflict: "user_id,word_id,kind", ignoreDuplicates: true }),
      );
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
  /** cards query scoped to a user, due by `iso`, and optionally to some words */
  private dueQuery(select: string, userId: string, iso: string, wordIds?: string[], head = false) {
    let q = this.sb.from("cards").select(select, head ? { count: "exact", head: true } : undefined)
      .eq("user_id", userId).lte("due", iso);
    if (wordIds) q = q.in("word_id", wordIds);
    return q;
  }
  async dueCards(userId: string, now: Date, reviewLimit: number, newLimit: number, wordIds?: string[]) {
    if (wordIds?.length === 0) return [];
    const iso = now.toISOString();
    const [reviews, fresh] = await Promise.all([
      this.dueQuery("*", userId, iso, wordIds).neq("state", 0).order("due", { ascending: true }).limit(reviewLimit),
      newLimit > 0
        ? // newest words first, while the video is still fresh
          this.dueQuery("*", userId, iso, wordIds).eq("state", 0).order("created_at", { ascending: false }).limit(newLimit)
        : Promise.resolve({ data: [], error: null }),
    ]);
    return [...(this.check(reviews) as unknown as CardRow[]), ...(this.check(fresh) as unknown as CardRow[])];
  }
  async dueWordIds(userId: string, now: Date) {
    const rows = this.check(await this.dueQuery("word_id", userId, now.toISOString())) as unknown as {
      word_id: string;
    }[];
    return rows.map((r) => r.word_id);
  }
  async countDue(userId: string, now: Date, wordIds?: string[]) {
    if (wordIds?.length === 0) return { review: 0, new: 0 };
    const iso = now.toISOString();
    const [r, n] = await Promise.all([
      this.dueQuery("id", userId, iso, wordIds, true).neq("state", 0),
      this.dueQuery("id", userId, iso, wordIds, true).eq("state", 0),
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
  /** Supabase returns at most 1000 rows per request, so long lists are read page by page. */
  private async paged<T>(page: (from: number, to: number) => PromiseLike<{ data: T[] | null; error: { message: string } | null }>) {
    const size = 1000;
    const out: T[] = [];
    for (let from = 0; ; from += size) {
      const rows = this.check(await page(from, from + size - 1)) ?? [];
      out.push(...rows);
      if (rows.length < size) return out;
    }
  }
  async reviewsSince(userId: string, since: Date) {
    return this.paged<ReviewLogRow>((from, to) =>
      this.sb.from("review_logs").select("user_id,card_id,rating,prev_state,reviewed_at")
        .eq("user_id", userId).gte("reviewed_at", since.toISOString())
        .order("reviewed_at").order("card_id").range(from, to),
    );
  }
  async listCards(userId: string) {
    return this.paged<CardRow>((from, to) =>
      this.sb.from("cards").select("*").eq("user_id", userId).order("id").range(from, to),
    );
  }

  async listDecks(userId: string) {
    return this.check(
      await this.sb.from("decks").select("*").eq("user_id", userId).order("name", { ascending: true }),
    ) as Deck[];
  }
  async getDeck(id: string) {
    if (!/^[0-9a-f-]{36}$/i.test(id)) return null;
    return this.check(await this.sb.from("decks").select("*").eq("id", id).maybeSingle()) as Deck | null;
  }
  async createDeck(deck: Deck) {
    const res = await this.sb.from("decks").insert(deck);
    if (res.error?.code === "23505") {
      const existing = (await this.listDecks(deck.user_id)).find(
        (d) => d.name.toLowerCase() === deck.name.toLowerCase(),
      );
      if (existing) return existing;
    }
    this.check(res);
    return deck;
  }
  async renameDeck(userId: string, id: string, name: string) {
    const res = await this.sb.from("decks").update({ name }).eq("id", id).eq("user_id", userId);
    if (res.error?.code === "23505") throw new DeckNameTakenError();
    this.check(res);
  }
  async deleteDeck(userId: string, id: string) {
    // sub-decks move to the top level (the foreign key's on delete set null)
    this.check(await this.sb.from("decks").delete().eq("id", id).eq("user_id", userId));
  }
  async setDeckParent(userId: string, id: string, parentId: string | null) {
    this.check(await this.sb.from("decks").update({ parent_id: parentId }).eq("id", id).eq("user_id", userId));
  }
  async listDeckWords(userId: string) {
    return this.check(await this.sb.from("deck_words").select("*").eq("user_id", userId)) as DeckWordRow[];
  }
  async deckWordIds(deckId: string) {
    const rows = this.check(
      await this.sb.from("deck_words").select("word_id").eq("deck_id", deckId).order("created_at", { ascending: false }),
    ) as { word_id: string }[];
    return rows.map((r) => r.word_id);
  }
  async addToDeck(rows: DeckWordRow[]) {
    if (rows.length === 0) return;
    this.check(await this.sb.from("deck_words").upsert(rows, { onConflict: "deck_id,word_id", ignoreDuplicates: true }));
  }
  async removeFromDeck(userId: string, deckId: string, wordIds: string[]) {
    this.check(
      await this.sb.from("deck_words").delete().eq("user_id", userId).eq("deck_id", deckId).in("word_id", wordIds),
    );
  }

  async getReportShare(userId: string) {
    const row = this.check(
      await this.sb.from("report_shares").select("token").eq("user_id", userId).maybeSingle(),
    ) as { token: string } | null;
    return row?.token ?? null;
  }
  async setReportShare(userId: string, token: string | null) {
    if (token) this.check(await this.sb.from("report_shares").upsert({ user_id: userId, token, created_at: new Date().toISOString() }, { onConflict: "user_id" }));
    else this.check(await this.sb.from("report_shares").delete().eq("user_id", userId));
  }
  async reportShareUser(token: string) {
    const row = this.check(
      await this.sb.from("report_shares").select("user_id").eq("token", token).maybeSingle(),
    ) as { user_id: string } | null;
    return row?.user_id ?? null;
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
}

// ---------------------------------------------------------------------------
// Local JSON file (development without Supabase)
// ---------------------------------------------------------------------------

interface LocalData {
  decks?: Deck[];
  deckWords?: DeckWordRow[];
  users: User[];
  settings: Record<string, Partial<Settings>>;
  shared: SharedWord[];
  userWords: UserWordRow[];
  cards: CardRow[];
  logs: ReviewLogRow[];
  push: PushSub[];
  /** user id -> report link token */
  reportShares?: Record<string, string>;
}

class LocalStore implements Store {
  private file = path.join(process.cwd(), ".data", "db-v2.json");
  private queue: Promise<unknown> = Promise.resolve();

  private async read(): Promise<LocalData> {
    try {
      const d = JSON.parse(await fs.readFile(this.file, "utf8")) as LocalData;
      // like migration 0005: the translation cards (production) are gone, with their history
      const gone = new Set(d.cards.filter((c) => (c.kind as string) === "production").map((c) => c.id));
      if (gone.size) {
        d.cards = d.cards.filter((c) => !gone.has(c.id));
        d.logs = d.logs.filter((l) => !gone.has(l.card_id));
      }
      return d;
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
  async getSharedWords(wordIds: string[]) {
    const set = new Set(wordIds);
    return (await this.read()).shared.filter((w) => set.has(w.id));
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
  async addManyToNotebook(rows: UserWordRow[], cards: CardRow[]) {
    await this.mutate((d) => {
      d.userWords.push(...rows);
      d.cards.push(...cards);
    });
  }
  async removeFromNotebook(userId: string, wordId: string) {
    await this.mutate((d) => {
      d.deckWords = (d.deckWords ?? []).filter((r) => !(r.user_id === userId && r.word_id === wordId));
      const mine = (c: CardRow) => c.user_id === userId && c.word_id === wordId;
      const cardIds = new Set(d.cards.filter(mine).map((c) => c.id));
      d.cards = d.cards.filter((c) => !mine(c));
      d.logs = d.logs.filter((l) => !cardIds.has(l.card_id));
      d.userWords = d.userWords.filter((r) => !(r.user_id === userId && r.word_id === wordId));
      if (!d.userWords.some((r) => r.word_id === wordId)) d.shared = d.shared.filter((w) => w.id !== wordId);
    });
  }

  async addCards(cards: CardRow[]) {
    await this.mutate((d) => {
      const key = (c: CardRow) => `${c.user_id}:${c.word_id}:${c.kind}`;
      const have = new Set(d.cards.map(key));
      d.cards.push(...cards.filter((c) => !have.has(key(c))));
    });
  }
  async listCardsForWord(userId: string, wordId: string) {
    return (await this.read()).cards.filter((c) => c.user_id === userId && c.word_id === wordId);
  }
  async getCard(userId: string, id: string) {
    return (await this.read()).cards.find((c) => c.user_id === userId && c.id === id) ?? null;
  }
  private async dueLocal(userId: string, now: Date, wordIds?: string[]) {
    const iso = now.toISOString();
    const only = wordIds ? new Set(wordIds) : null;
    return (await this.read()).cards
      .filter((c) => c.user_id === userId && c.due <= iso && (!only || only.has(c.word_id)))
      .sort((a, b) => a.due.localeCompare(b.due));
  }
  async dueCards(userId: string, now: Date, reviewLimit: number, newLimit: number, wordIds?: string[]) {
    const due = await this.dueLocal(userId, now, wordIds);
    return [
      ...due.filter((c) => c.state !== 0).slice(0, reviewLimit),
      ...due
        .filter((c) => c.state === 0)
        .sort((a, b) => b.created_at.localeCompare(a.created_at)) // newest words first
        .slice(0, Math.max(0, newLimit)),
    ];
  }
  async dueWordIds(userId: string, now: Date) {
    return (await this.dueLocal(userId, now)).map((c) => c.word_id);
  }
  async countDue(userId: string, now: Date, wordIds?: string[]) {
    const due = await this.dueLocal(userId, now, wordIds);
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
  async listCards(userId: string) {
    return (await this.read()).cards.filter((c) => c.user_id === userId);
  }

  async listDecks(userId: string) {
    return ((await this.read()).decks ?? [])
      .filter((x) => x.user_id === userId)
      .sort((a, b) => a.name.localeCompare(b.name));
  }
  async getDeck(id: string) {
    return ((await this.read()).decks ?? []).find((x) => x.id === id) ?? null;
  }
  async createDeck(deck: Deck) {
    return this.mutate((d) => {
      d.decks ??= [];
      const existing = d.decks.find(
        (x) => x.user_id === deck.user_id && x.name.toLowerCase() === deck.name.toLowerCase(),
      );
      if (existing) return existing;
      d.decks.push(deck);
      return deck;
    });
  }
  async renameDeck(userId: string, id: string, name: string) {
    await this.mutate((d) => {
      const decks = d.decks ?? [];
      if (decks.some((x) => x.user_id === userId && x.id !== id && x.name.toLowerCase() === name.toLowerCase())) {
        throw new DeckNameTakenError();
      }
      const deck = decks.find((x) => x.id === id && x.user_id === userId);
      if (deck) deck.name = name;
    });
  }
  async deleteDeck(userId: string, id: string) {
    await this.mutate((d) => {
      const gone = (d.decks ?? []).some((x) => x.id === id && x.user_id === userId);
      if (!gone) return;
      d.decks = (d.decks ?? []).filter((x) => x.id !== id);
      for (const x of d.decks) if (x.parent_id === id) x.parent_id = null;
      d.deckWords = (d.deckWords ?? []).filter((r) => r.deck_id !== id);
    });
  }
  async setDeckParent(userId: string, id: string, parentId: string | null) {
    await this.mutate((d) => {
      const deck = (d.decks ?? []).find((x) => x.id === id && x.user_id === userId);
      if (deck) deck.parent_id = parentId;
    });
  }
  async listDeckWords(userId: string) {
    return ((await this.read()).deckWords ?? []).filter((r) => r.user_id === userId);
  }
  async deckWordIds(deckId: string) {
    return ((await this.read()).deckWords ?? [])
      .filter((r) => r.deck_id === deckId)
      .sort((a, b) => b.created_at.localeCompare(a.created_at))
      .map((r) => r.word_id);
  }
  async addToDeck(rows: DeckWordRow[]) {
    await this.mutate((d) => {
      d.deckWords ??= [];
      for (const r of rows) {
        if (!d.deckWords.some((x) => x.deck_id === r.deck_id && x.word_id === r.word_id)) d.deckWords.push(r);
      }
    });
  }
  async removeFromDeck(userId: string, deckId: string, wordIds: string[]) {
    const set = new Set(wordIds);
    await this.mutate((d) => {
      d.deckWords = (d.deckWords ?? []).filter(
        (r) => !(r.user_id === userId && r.deck_id === deckId && set.has(r.word_id)),
      );
    });
  }

  async getReportShare(userId: string) {
    return (await this.read()).reportShares?.[userId] ?? null;
  }
  async setReportShare(userId: string, token: string | null) {
    await this.mutate((d) => {
      d.reportShares ??= {};
      if (token) d.reportShares[userId] = token;
      else delete d.reportShares[userId];
    });
  }
  async reportShareUser(token: string) {
    const shares = (await this.read()).reportShares ?? {};
    return Object.keys(shares).find((u) => shares[u] === token) ?? null;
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
