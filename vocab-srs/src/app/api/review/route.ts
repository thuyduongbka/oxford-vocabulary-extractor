import { NextResponse, type NextRequest } from "next/server";
import { Rating, type Grade } from "ts-fsrs";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { dueSummary, todayStats } from "@/lib/queue";
import { applyReview, humanInterval, previewIntervals } from "@/lib/srs";

/** GET: the current study queue (due reviews first, then today's allowance of new cards). */
export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const store = db();
    const settings = await store.getSettings(userId);
    const now = new Date();
    const stats = await todayStats(userId, settings, now);
    const [cards, summary] = await Promise.all([
      store.dueCards(userId, now, 200, stats.newRemaining),
      dueSummary(userId, settings, now, stats),
    ]);
    const words = new Map(
      (await store.getWords(userId, [...new Set(cards.map((c) => c.word_id))])).map((w) => [w.id, w]),
    );
    const items = cards
      .filter((c) => words.has(c.word_id))
      .map((card) => ({ card, word: words.get(card.word_id)!, intervals: previewIntervals(card, now) }));
    return NextResponse.json({ items, summary });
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
