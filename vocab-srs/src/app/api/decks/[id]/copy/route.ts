import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { addWordsToDecks, deckTreeWordIds } from "@/lib/decks";
import { newCardsForWord } from "@/lib/srs";

/**
 * POST: add a shared deck (with the words of its sub-decks) to my notebook as one deck of mine with the same name. Words I don't have yet are
 * added as references to the existing analyses (new cards, no AI call, nothing duplicated).
 */
export async function POST(req: NextRequest, ctx: RouteContext<"/api/decks/[id]/copy">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    const store = db();
    const source = await store.getDeck(id);
    if (!source) return NextResponse.json({ error: "Không tìm thấy bộ thẻ" }, { status: 404 });
    if (source.user_id === userId) return NextResponse.json({ error: "Đây là bộ thẻ của bạn" }, { status: 400 });

    const wordIds = (await store.getSharedWords(await deckTreeWordIds(source))).map((w) => w.id);
    const have = new Set((await store.getWords(userId, wordIds)).map((w) => w.id));
    const missing = wordIds.filter((w) => !have.has(w));
    const now = new Date();
    await store.addManyToNotebook(
      missing.map((word_id) => ({
        id: crypto.randomUUID(),
        user_id: userId,
        word_id,
        context: null,
        source_url: null,
        context_meaning_vi: null,
        created_at: now.toISOString(),
      })),
      missing.flatMap((w) => newCardsForWord(userId, w, now)),
    );
    const deck = await store.createDeck({
      id: crypto.randomUUID(),
      user_id: userId,
      name: source.name,
      created_at: now.toISOString(),
    });
    await addWordsToDecks(userId, [deck], wordIds);
    return NextResponse.json({ deckId: deck.id, added: missing.length, total: wordIds.length });
  } catch (e) {
    return jsonError(e);
  }
}
