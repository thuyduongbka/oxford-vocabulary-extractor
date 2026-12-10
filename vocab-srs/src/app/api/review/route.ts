import { NextResponse, type NextRequest } from "next/server";
import { Rating, type Grade } from "ts-fsrs";
import { jsonError, requireAuth } from "@/lib/auth";
import { db } from "@/lib/db";
import { dueSummary, todayStats } from "@/lib/queue";
import { applyReview, previewIntervals } from "@/lib/srs";
import type { Word } from "@/lib/types";

/** GET: the current study queue (due reviews first, then today's allowance of new cards). */
export async function GET(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const store = db();
    const settings = await store.getSettings();
    const now = new Date();
    const stats = await todayStats(settings, now);
    const cards = await store.dueCards(now, 200, stats.newRemaining);
    const wordIds = [...new Set(cards.map((c) => c.word_id))];
    const words = new Map<string, Word>();
    await Promise.all(
      wordIds.map(async (id) => {
        const w = await store.getWord(id);
        if (w) words.set(id, w);
      }),
    );
    const items = cards
      .filter((c) => words.has(c.word_id))
      .map((card) => ({ card, word: words.get(card.word_id)!, intervals: previewIntervals(card, now) }));
    return NextResponse.json({ items, summary: await dueSummary(settings, now) });
  } catch (e) {
    return jsonError(e);
  }
}

/** POST { cardId, rating }: record an answer and reschedule the card. */
export async function POST(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const { cardId, rating } = (await req.json()) as { cardId?: string; rating?: number };
    if (!cardId || ![Rating.Again, Rating.Hard, Rating.Good, Rating.Easy].includes(rating as Rating)) {
      return NextResponse.json({ error: "Dữ liệu không hợp lệ" }, { status: 400 });
    }
    const store = db();
    const card = await store.getCard(cardId);
    if (!card) return NextResponse.json({ error: "Không tìm thấy thẻ" }, { status: 404 });
    const now = new Date();
    const updated = applyReview(card, rating as Grade, now);
    await store.updateCard(updated);
    await store.addReviewLog({
      card_id: card.id,
      rating: rating!,
      prev_state: card.state,
      reviewed_at: now.toISOString(),
    });
    return NextResponse.json({ card: updated, intervals: previewIntervals(updated, now) });
  } catch (e) {
    return jsonError(e);
  }
}
