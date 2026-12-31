import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db, DeckNameTakenError } from "@/lib/db";
import { addWordsToDecks, canNest, cleanDeckName, subDeckIds, treeWordIds } from "@/lib/decks";
import type { Word } from "@/lib/types";

/**
 * GET: my deck with its own words, its parent and its sub-decks (with word counts that include
 * their own sub-decks), and the decks it may be moved into; or, through a shared link, someone else's deck showing only the shared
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
    const [decks, links] = await Promise.all([store.listDecks(deck.user_id), store.listDeckWords(deck.user_id)]);
    const parent = decks.find((d) => d.id === deck.parent_id);
    const children = decks
      .filter((d) => d.parent_id === deck.id)
      .map((d) => ({
        id: d.id,
        name: d.name,
        count: treeWordIds(decks, links, d.id).length,
        subDecks: decks.filter((x) => x.parent_id === d.id).length,
      }));
    const allWordIds = treeWordIds(decks, links, deck.id);
    const info = {
      deck: { id: deck.id, name: deck.name },
      parent: parent ? { id: parent.id, name: parent.name } : null,
      children,
      totalWords: allWordIds.length,
    };
    // the owner sees the deck's own words; a shared link shows the whole tree's words
    const wordIds = deck.user_id === userId ? await store.deckWordIds(deck.id) : allWordIds;
    const order = new Map(wordIds.map((w, i) => [w, i]));
    const sorted = (ws: Word[]) => ws.sort((a, b) => (order.get(a.id) ?? 0) - (order.get(b.id) ?? 0));

    if (deck.user_id === userId) {
      const blocked = new Set([deck.id, ...subDeckIds(decks, deck.id)]);
      return NextResponse.json({
        ...info,
        owner: true,
        // decks this one may move into: not itself or its own sub-decks
        moveTargets: decks.filter((d) => !blocked.has(d.id)).map((d) => ({ id: d.id, name: d.name })),
        // existing decks that may be put inside this one
        childCandidates: decks
          .filter((d) => d.parent_id !== deck.id && canNest(decks, d.id, deck.id))
          .map((d) => ({ id: d.id, name: d.name })),
        words: sorted(await store.getWords(userId, wordIds)),
      });
    }
    const [shared, mine] = await Promise.all([store.getSharedWords(wordIds), store.getWords(userId, wordIds)]);
    return NextResponse.json({
      ...info,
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
 * PATCH { name }: rename; { parentId }: move inside another of my decks, or to the top level when null;
 * { addWordIds }: put words from my notebook in the deck;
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
    const body = (await req.json()) as {
      name?: string;
      parentId?: string | null;
      addWordIds?: string[];
      removeWordIds?: string[];
    };
    if (body.parentId !== undefined) {
      if (body.parentId === null) await store.setDeckParent(userId, id, null);
      else if (canNest(await store.listDecks(userId), id, String(body.parentId))) {
        await store.setDeckParent(userId, id, String(body.parentId));
      } else {
        return NextResponse.json({ error: "Không thể đặt bộ thẻ vào chính nó hoặc bộ con của nó" }, { status: 400 });
      }
    }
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

/** DELETE: remove the deck only; its words stay in the notebook and its sub-decks move up to the top level. */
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
