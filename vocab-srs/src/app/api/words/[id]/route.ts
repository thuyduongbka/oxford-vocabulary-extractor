import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { addWordsToDecks, resolveDecks } from "@/lib/decks";

/** GET: the phrase from my notebook, or (for a shared link) the shared analysis with inNotebook=false. */
export async function GET(req: NextRequest, ctx: RouteContext<"/api/words/[id]">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    const store = db();
    const word = await store.getWord(userId, id);
    if (word) {
      const [cards, decks, links] = await Promise.all([
        store.listCardsForWord(userId, id),
        store.listDecks(userId),
        store.listDeckWords(userId),
      ]);
      const deckIds = links.filter((l) => l.word_id === id).map((l) => l.deck_id);
      return NextResponse.json({ word, cards, inNotebook: true, decks, deckIds });
    }
    const shared = await store.getSharedWord(id);
    if (!shared) return NextResponse.json({ error: "Không tìm thấy" }, { status: 404 });
    return NextResponse.json({
      word: {
        id: shared.id,
        phrase: shared.phrase,
        analysis: { ...shared.analysis, context_meaning_vi: "" },
        context: null,
        source_url: null,
        created_at: shared.created_at,
      },
      cards: [],
      inNotebook: false,
    });
  } catch (e) {
    return jsonError(e);
  }
}

/** PATCH { deckIds, newDecks? }: set exactly which of my decks this word is in. */
export async function PATCH(req: NextRequest, ctx: RouteContext<"/api/words/[id]">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    const store = db();
    if (!(await store.getWord(userId, id))) return NextResponse.json({ error: "Từ này không có trong sổ" }, { status: 404 });
    const body = (await req.json()) as { deckIds?: string[]; newDecks?: string[] };
    const want = await resolveDecks(userId, body.deckIds, body.newDecks);
    const current = (await store.listDeckWords(userId)).filter((l) => l.word_id === id).map((l) => l.deck_id);
    const wantIds = new Set(want.map((d) => d.id));
    await Promise.all(current.filter((d) => !wantIds.has(d)).map((d) => store.removeFromDeck(userId, d, [id])));
    await addWordsToDecks(userId, want.filter((d) => !current.includes(d.id)), [id]);
    return NextResponse.json({ deckIds: [...wantIds], decks: await store.listDecks(userId) });
  } catch (e) {
    return jsonError(e);
  }
}

export async function DELETE(req: NextRequest, ctx: RouteContext<"/api/words/[id]">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    await db().removeFromNotebook(userId, id);
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e);
  }
}
