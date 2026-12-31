import "server-only";
import { db } from "./db";
import { KIND_DELAY_DAYS, newCardsForWord } from "./srs";
import type { CardKind, Settings } from "./types";

const CARD_KINDS_VERSION = 2;

/**
 * Words saved before a card type existed get a card of that type, once per user. The new cards
 * keep the word's own date, so "newest words first" stays right, and they are new cards, so the
 * daily new-card limit still applies to them.
 */
export async function ensureCardKinds(userId: string, settings: Settings) {
  if ((settings.cardKinds ?? 1) >= CARD_KINDS_VERSION) return;
  const store = db();
  const [words, cards] = await Promise.all([store.listWords(userId), store.listCards(userId)]);
  const have = new Set(cards.map((c) => `${c.word_id}:${c.kind}`));
  const all = Object.keys(KIND_DELAY_DAYS) as CardKind[];
  const missing = words.flatMap((w) => {
    const kinds = all.filter((k) => !have.has(`${w.id}:${k}`));
    return kinds.length ? newCardsForWord(userId, w.id, new Date(w.created_at), kinds) : [];
  });
  if (missing.length) await store.addCards(missing);
  await store.saveSettings(userId, { ...settings, cardKinds: CARD_KINDS_VERSION });
}
