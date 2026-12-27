import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db, DeckNameTakenError } from "@/lib/db";
import { addWordsToDecks, cleanDeckName } from "@/lib/decks";
import type { Word } from "@/lib/types";

/**
 * GET: my deck with its words; or, through a shared link, someone else's deck showing only the shared
 * analyses (never their notes) and which of its words I already have.
 */
export async function GET(req: NextRequest, ctx: RouteContext<"/api/decks/[id]">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    const store = db();
    const deck = await store.getDeck(id);
    if (!deck) return NextResponse.json({ error: "Không tìm thấy bộ thẻ" }, { status: 404 });
    const wordIds = await store.deckWordIds(deck.id);
    const order = new Map(wordIds.map((w, i) => [w, i]));
    const sorted = (ws: Word[]) => ws.sort((a, b) => (order.get(a.id) ?? 0) - (order.get(b.id) ?? 0));

    if (deck.user_id === userId) {
      return NextResponse.json({
        deck: { id: deck.id, name: deck.name },
        owner: true,
        words: sorted(await store.getWords(userId, wordIds)),
      });
    }
    const [shared, mine] = await Promise.all([store.getSharedWords(wordIds), store.getWords(userId, wordIds)]);
    return NextResponse.json({
      deck: { id: deck.id, name: deck.name },
      owner: false,
      words: sorted(
        shared.map((w) => ({
          id: w.id,
          phrase: w.phrase,
          analysis: { ...w.analysis, context_meaning_vi: "" },
          context: null,
          source_url: null,
          created_at: w.created_at,
        })),
      ),
      inNotebook: mine.map((w) => w.id),
    });
  } catch (e) {
    return jsonError(e);
  }
}

/**
 * PATCH { name }: rename; { addWordIds }: put words from my notebook in the deck;
 * { removeWordIds }: take words out of the deck (they stay in the notebook).
 */
export async function PATCH(req: NextRequest, ctx: RouteContext<"/api/decks/[id]">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    const store = db();
    const deck = await store.getDeck(id);
    if (deck?.user_id !== userId) return NextResponse.json({ error: "Không tìm thấy bộ thẻ" }, { status: 404 });
    const body = (await req.json()) as { name?: string; addWordIds?: string[]; removeWordIds?: string[] };
    if (body.name !== undefined) {
      const name = cleanDeckName(body.name);
      if (!name) return NextResponse.json({ error: "Tên bộ thẻ cần 1–40 ký tự" }, { status: 400 });
      await store.renameDeck(userId, id, name);
    }
    if (Array.isArray(body.addWordIds) && body.addWordIds.length) {
      // only words already in my notebook
      const mine = await store.getWords(userId, body.addWordIds.map(String));
      await addWordsToDecks(userId, [deck], mine.map((w) => w.id));
    }
    if (Array.isArray(body.removeWordIds) && body.removeWordIds.length) {
      await store.removeFromDeck(userId, id, body.removeWordIds.map(String));
    }
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e, e instanceof DeckNameTakenError ? 409 : 500);
  }
}

/** DELETE: remove the deck only; its words stay in the notebook. */
export async function DELETE(req: NextRequest, ctx: RouteContext<"/api/decks/[id]">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    await db().deleteDeck(userId, id);
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e);
  }
}
