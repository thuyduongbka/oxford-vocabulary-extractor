import "server-only";
import { db } from "./db";
import type { Deck } from "./types";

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
