import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { cleanDeckName } from "@/lib/decks";

/** GET: my decks with how many words each holds and how many of their cards are due now. */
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
    return NextResponse.json({
      decks: decks.map((d) => {
        const words = links.filter((l) => l.deck_id === d.id).map((l) => l.word_id);
        return { id: d.id, name: d.name, count: words.length, due: words.reduce((n, w) => n + (dueByWord.get(w) ?? 0), 0) };
      }),
    });
  } catch (e) {
    return jsonError(e);
  }
}

/** POST { name }: create a deck (or get the one with that name). */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { name } = (await req.json()) as { name?: string };
    const clean = cleanDeckName(name);
    if (!clean) return NextResponse.json({ error: "Tên bộ thẻ cần 1–40 ký tự" }, { status: 400 });
    const deck = await db().createDeck({ id: crypto.randomUUID(), user_id: userId, name: clean, created_at: new Date().toISOString() });
    return NextResponse.json({ deck });
  } catch (e) {
    return jsonError(e);
  }
}
