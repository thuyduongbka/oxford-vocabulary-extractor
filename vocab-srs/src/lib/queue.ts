import "server-only";
import { db } from "./db";
import { startOfDayIn } from "./time";
import type { Settings } from "./types";

/** How many new cards may still be introduced today, and how many reviews were done today. */
export async function todayStats(userId: string, settings: Settings, now = new Date()) {
  const logs = await db().reviewsSince(userId, startOfDayIn(settings.timezone, now));
  const newIntroduced = new Set(logs.filter((l) => l.prev_state === 0).map((l) => l.card_id)).size;
  return {
    reviewedToday: logs.length,
    newIntroduced,
    newRemaining: Math.max(0, settings.newPerDay - newIntroduced),
  };
}

type TodayStats = Awaited<ReturnType<typeof todayStats>>;

/** Number of cards the learner should study right now (reviews + allowed new cards). */
export async function dueSummary(userId: string, settings: Settings, now = new Date(), knownStats?: TodayStats) {
  const [count, stats] = await Promise.all([
    db().countDue(userId, now),
    knownStats ?? todayStats(userId, settings, now),
  ]);
  const newAvailable = Math.min(count.new, stats.newRemaining);
  return { review: count.review, new: newAvailable, total: count.review + newAvailable, ...stats };
}
