import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { canNest, cleanDeckName, subDeckIds } from "@/lib/decks";

/**
 * GET: my decks. Each counts the words of itself and its sub-decks (each word once) and how many
 * of their cards are due now; `parent_id` places it in the tree.
 */
export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const store = db();
    const [decks, links, dueWordIds] = await Promise.all([
      store.listDecks(userId),
      store.listDeckWords(userId),
      store.dueWordIds(userId, new Date()),
    ]);
    const dueByWord = new Map<string, number>();
    for (const w of dueWordIds) dueByWord.set(w, (dueByWord.get(w) ?? 0) + 1);
    const wordsByDeck = new Map<string, string[]>();
    for (const l of links) (wordsByDeck.get(l.deck_id) ?? wordsByDeck.set(l.deck_id, []).get(l.deck_id)!).push(l.word_id);
    return NextResponse.json({
      decks: decks.map((d) => {
        const subs = subDeckIds(decks, d.id);
        const words = new Set([d.id, ...subs].flatMap((id) => wordsByDeck.get(id) ?? []));
        return {
          id: d.id,
          name: d.name,
          parent_id: d.parent_id ?? null,
          subDecks: decks.filter((x) => x.parent_id === d.id).length,
          count: words.size,
          due: [...words].reduce((n, w) => n + (dueByWord.get(w) ?? 0), 0),
        };
      }),
    });
  } catch (e) {
    return jsonError(e);
  }
}

/** POST { name, parentId? }: create a deck (or get the one with that name), optionally inside another. */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { name, parentId } = (await req.json()) as { name?: string; parentId?: string | null };
    const clean = cleanDeckName(name);
    if (!clean) return NextResponse.json({ error: "Tên bộ thẻ cần 1–40 ký tự" }, { status: 400 });
    const store = db();
    const decks = await store.listDecks(userId);
    if (parentId && !decks.some((d) => d.id === parentId)) {
      return NextResponse.json({ error: "Không tìm thấy bộ thẻ cha" }, { status: 404 });
    }
    const deck = await store.createDeck({
      id: crypto.randomUUID(),
      user_id: userId,
      name: clean,
      created_at: new Date().toISOString(),
      parent_id: parentId || null,
    });
    // the name already existed: move that deck in, unless that would make a loop
    if (parentId && deck.parent_id !== parentId && canNest(decks, deck.id, parentId)) {
      await store.setDeckParent(userId, deck.id, parentId);
    }
    return NextResponse.json({ deck });
  } catch (e) {
    return jsonError(e);
  }
}
