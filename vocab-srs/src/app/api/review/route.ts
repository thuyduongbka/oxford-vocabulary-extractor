import { NextResponse, type NextRequest } from "next/server";
import { Rating, type Grade } from "ts-fsrs";
import { jsonError, requireUser } from "@/lib/auth";
import { ensureCardKinds } from "@/lib/cards";
import { db } from "@/lib/db";
import { deckTreeWordIds } from "@/lib/decks";
import { dueSummary, todayStats } from "@/lib/queue";
import { applyReview, humanInterval, previewIntervals } from "@/lib/srs";

/** GET: the current study queue (due reviews first, then today's allowance of new cards). */
export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const store = db();
    const settings = await store.getSettings(userId);
    await ensureCardKinds(userId, settings);
    const now = new Date();
    const stats = await todayStats(userId, settings, now);
    // ?deck=<id>: only the words of that deck and its sub-decks (same schedule and daily new-card limit)
    const deckId = req.nextUrl.searchParams.get("deck");
    const deck = deckId ? await store.getDeck(deckId) : null;
    if (deckId && deck?.user_id !== userId) return NextResponse.json({ error: "Không tìm thấy bộ thẻ" }, { status: 404 });
    const only = deck ? await deckTreeWordIds(deck) : undefined;
    // ?extra=N: N new cards beyond today's limit ("Học thêm")
    const extra = Math.min(100, Math.max(0, Math.floor(Number(req.nextUrl.searchParams.get("extra")) || 0)));
    const [cards, summary, due] = await Promise.all([
      store.dueCards(userId, now, 200, stats.newRemaining + extra, only),
      dueSummary(userId, settings, now, stats),
      store.countDue(userId, now, only),
    ]);
    // new cards that are due but held back by the daily limit
    const newWaiting = Math.max(0, due.new - cards.filter((c) => c.state === 0).length);
    const words = new Map(
      (await store.getWords(userId, [...new Set(cards.map((c) => c.word_id))])).map((w) => [w.id, w]),
    );
    const items = cards
      .filter((c) => words.has(c.word_id))
      .map((card) => ({ card, word: words.get(card.word_id)!, intervals: previewIntervals(card, now) }));
    return NextResponse.json({
      items,
      summary,
      newWaiting,
      newPerDay: settings.newPerDay,
      deck: deck ? { id: deck.id, name: deck.name } : null,
    });
  } catch (e) {
    return jsonError(e);
  }
}

/** POST { cardId, rating }: record an answer and reschedule the card. */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { cardId, rating } = (await req.json()) as { cardId?: string; rating?: number };
    if (!cardId || ![Rating.Again, Rating.Hard, Rating.Good, Rating.Easy].includes(rating as Rating)) {
      return NextResponse.json({ error: "Dữ liệu không hợp lệ" }, { status: 400 });
    }
    const store = db();
    const card = await store.getCard(userId, cardId);
    if (!card) return NextResponse.json({ error: "Không tìm thấy thẻ" }, { status: 404 });
    const now = new Date();
    const updated = applyReview(card, rating as Grade, now);
    await store.updateCard(updated);
    await store.addReviewLog({
      user_id: userId,
      card_id: card.id,
      rating: rating!,
      prev_state: card.state,
      reviewed_at: now.toISOString(),
    });
    return NextResponse.json({
      card: updated,
      intervals: previewIntervals(updated, now),
      next: humanInterval(new Date(updated.due).getTime() - now.getTime()),
    });
  } catch (e) {
    return jsonError(e);
  }
}
