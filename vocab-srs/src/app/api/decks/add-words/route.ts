import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { addWordsToDecks, resolveDecks } from "@/lib/decks";

/**
 * POST { wordIds, deckIds?, newDecks? }: put several words from my notebook into my decks,
 * creating the decks named in `newDecks` first. Words already in a deck stay as they are.
 */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const body = (await req.json()) as { wordIds?: unknown; deckIds?: unknown; newDecks?: unknown };
    const ids = Array.isArray(body.wordIds) ? body.wordIds.filter((x): x is string => typeof x === "string") : [];
    if (ids.length === 0) return NextResponse.json({ error: "Chưa chọn từ nào" }, { status: 400 });
    if (ids.length > 2000) return NextResponse.json({ error: "Chọn tối đa 2000 từ mỗi lần" }, { status: 400 });
    const store = db();
    // only words in my own notebook
    const mine = (await store.getWords(userId, ids)).map((w) => w.id);
    const decks = await resolveDecks(userId, body.deckIds, body.newDecks);
    if (decks.length === 0) return NextResponse.json({ error: "Chưa chọn bộ thẻ" }, { status: 400 });
    await addWordsToDecks(userId, decks, mine);
    return NextResponse.json({ added: mine.length, decks: decks.map((d) => ({ id: d.id, name: d.name })) });
  } catch (e) {
    return jsonError(e);
  }
}
