import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { startOfDayIn } from "@/lib/time";

/** GET: the cards I reviewed today (in my time zone), newest first, with how I rated them last. */
export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const store = db();
    const settings = await store.getSettings(userId);
    const logs = await store.reviewsSince(userId, startOfDayIn(settings.timezone));
    const byCard = new Map<string, { times: number; lastRating: number; lastAt: string }>();
    for (const l of logs) {
      const c = byCard.get(l.card_id);
      if (!c) byCard.set(l.card_id, { times: 1, lastRating: l.rating, lastAt: l.reviewed_at });
      else {
        c.times++;
        if (l.reviewed_at > c.lastAt) Object.assign(c, { lastRating: l.rating, lastAt: l.reviewed_at });
      }
    }
    const cards = (await store.listCards(userId)).filter((c) => byCard.has(c.id));
    const words = new Map((await store.getWords(userId, [...new Set(cards.map((c) => c.word_id))])).map((w) => [w.id, w]));
    const items = cards
      .filter((c) => words.has(c.word_id))
      .map((c) => {
        const w = words.get(c.word_id)!;
        return {
          cardId: c.id,
          kind: c.kind,
          wordId: w.id,
          headword: w.analysis.headword || w.phrase,
          meaning_vi: w.analysis.meaning_vi,
          ...byCard.get(c.id)!,
        };
      })
      .sort((a, b) => b.lastAt.localeCompare(a.lastAt));
    return NextResponse.json({ items });
  } catch (e) {
    return jsonError(e);
  }
}
