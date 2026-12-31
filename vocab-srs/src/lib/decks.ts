import "server-only";
import { db } from "./db";
import type { Deck, DeckWordRow } from "./types";

export function cleanDeckName(name: unknown): string | null {
  if (typeof name !== "string") return null;
  const n = name.replace(/\s+/g, " ").trim();
  return n && n.length <= 40 ? n : null;
}

/** Ids among `deckIds` that belong to the user, plus decks created for `newNames`. */
export async function resolveDecks(userId: string, deckIds: unknown, newNames: unknown): Promise<Deck[]> {
  const store = db();
  const mine = await store.listDecks(userId);
  const wanted = new Set(Array.isArray(deckIds) ? deckIds.filter((x) => typeof x === "string") : []);
  const out = mine.filter((d) => wanted.has(d.id));
  for (const raw of Array.isArray(newNames) ? newNames.slice(0, 10) : []) {
    const name = cleanDeckName(raw);
    if (!name) continue;
    const deck = await store.createDeck({ id: crypto.randomUUID(), user_id: userId, name, created_at: new Date().toISOString() });
    if (!out.some((d) => d.id === deck.id)) out.push(deck);
  }
  return out;
}

export async function addWordsToDecks(userId: string, decks: Deck[], wordIds: string[]) {
  const now = new Date().toISOString();
  await db().addToDeck(
    decks.flatMap((d) => wordIds.map((word_id) => ({ deck_id: d.id, user_id: userId, word_id, created_at: now }))),
  );
}

/** Ids of every deck inside `id`, at any depth (never `id` itself; safe against loops). */
export function subDeckIds(decks: Pick<Deck, "id" | "parent_id">[], id: string): string[] {
  const out: string[] = [];
  const seen = new Set([id]);
  for (let i = -1; i < out.length; i++) {
    const parent = i < 0 ? id : out[i];
    for (const d of decks) {
      if (d.parent_id === parent && !seen.has(d.id)) {
        seen.add(d.id);
        out.push(d.id);
      }
    }
  }
  return out;
}

/** Whether `id` may sit inside `parentId`: same owner's deck, and not itself or one of its sub-decks. */
export function canNest(decks: Pick<Deck, "id" | "parent_id">[], id: string, parentId: string): boolean {
  return parentId !== id && decks.some((d) => d.id === parentId) && !subDeckIds(decks, id).includes(parentId);
}

/**
 * Words of a deck and all its sub-decks, each once, newest first. A big deck holds every word of
 * the smaller decks inside it.
 */
export async function deckTreeWordIds(deck: Deck): Promise<string[]> {
  const store = db();
  const [decks, links] = await Promise.all([store.listDecks(deck.user_id), store.listDeckWords(deck.user_id)]);
  return treeWordIds(decks, links, deck.id);
}

/** deckTreeWordIds, from decks and links already loaded. */
export function treeWordIds(decks: Pick<Deck, "id" | "parent_id">[], links: DeckWordRow[], id: string): string[] {
  const ids = new Set([id, ...subDeckIds(decks, id)]);
  const seen = new Set<string>();
  return links
    .filter((l) => ids.has(l.deck_id))
    .sort((a, b) => b.created_at.localeCompare(a.created_at))
    .map((l) => l.word_id)
    .filter((w) => !seen.has(w) && seen.add(w));
}
