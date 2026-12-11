import { NextResponse, type NextRequest } from "next/server";
import { timingSafeEqual } from "crypto";
import { jsonError } from "@/lib/auth";
import { db, type PushSub } from "@/lib/db";
import { pushConfigured, sendToSubs } from "@/lib/push";
import { dueSummary } from "@/lib/queue";
import { localTimeIn, parseTime, TIME_STEP_MIN } from "@/lib/time";
import type { Settings } from "@/lib/types";
import { currentWordSlot, pickWord, rememberWord, wordPayload } from "@/lib/wordpush";

export const maxDuration = 60;

function authorized(req: NextRequest) {
  const secret = process.env.CRON_SECRET;
  if (!secret) return false;
  // Vercel Cron sends "Authorization: Bearer <CRON_SECRET>"; external cron services can use ?key=
  const given =
    req.headers.get("authorization")?.replace(/^Bearer\s+/i, "") ?? req.nextUrl.searchParams.get("key") ?? "";
  const a = Buffer.from(given);
  const b = Buffer.from(secret);
  return a.length === b.length && timingSafeEqual(a, b);
}

/**
 * Called by a scheduler (Vercel Cron daily, or cron-job.org every 15 minutes). For each user with a
 * device registered, in that user's time zone:
 * - review reminder: when one of their reminder times started in the last 15 minutes and cards are due;
 * - word of the moment: a silent notification with one notebook word every N hours in their window.
 * Each is sent once per slot. `?force=1` sends a review reminder now (for testing).
 */
export async function GET(req: NextRequest) {
  if (!authorized(req)) return NextResponse.json({ error: "unauthorized" }, { status: 401 });
  try {
    if (!pushConfigured()) return NextResponse.json({ skipped: "push not configured" });
    const store = db();
    const force = req.nextUrl.searchParams.get("force") === "1";
    const byUser = new Map<string, PushSub[]>();
    for (const s of await store.listPushSubs()) {
      if (!s.user_id) continue;
      byUser.set(s.user_id, [...(byUser.get(s.user_id) ?? []), s]);
    }

    const results = await Promise.all(
      [...byUser].map(async ([userId, subs]) => {
        const settings = await store.getSettings(userId);
        const now = localTimeIn(settings.timezone);
        const out: string[] = [];
        let changed: Partial<Settings> = {};

        // review reminder
        const time = settings.notifyTimes.find((t) => {
          const m = parseTime(t);
          return m !== null && now.minutes - m >= 0 && now.minutes - m < TIME_STEP_MIN;
        });
        const slot = `${now.date}T${time ?? "force"}`;
        if ((force || time) && (force || settings.lastNotifiedSlot !== slot)) {
          const due = await dueSummary(userId, settings);
          if (due.total > 0) {
            const parts = [];
            if (due.review) parts.push(`${due.review} thẻ cần ôn`);
            if (due.new) parts.push(`${due.new} thẻ mới`);
            const r = await sendToSubs(subs, {
              title: "Đến giờ ôn từ vựng 📚",
              body: `Bạn có ${parts.join(" và ")}. Chỉ mất vài phút thôi!`,
              url: "/review",
            });
            if (r.sent > 0) changed = { ...changed, lastNotifiedSlot: slot };
            out.push(`review sent ${r.sent}`);
          } else out.push("review: nothing due");
        }

        // word of the moment
        const wordTime = currentWordSlot(settings, now.minutes);
        const wordSlot = `${now.date}T${wordTime}`;
        if (wordTime && settings.lastWordSlot !== wordSlot) {
          const word = await pickWord(userId, settings.recentWordIds);
          if (word) {
            const r = await sendToSubs(subs, wordPayload(word));
            if (r.sent > 0) {
              changed = { ...changed, lastWordSlot: wordSlot, recentWordIds: rememberWord(settings, word.id) };
            }
            out.push(`word sent ${r.sent}`);
          }
        }

        if (Object.keys(changed).length > 0) await store.saveSettings(userId, { ...settings, ...changed });
        return out.join(", ") || "nothing now";
      }),
    );
    const tally: Record<string, number> = {};
    for (const r of results) tally[r] = (tally[r] ?? 0) + 1;
    return NextResponse.json({ users: byUser.size, results: tally });
  } catch (e) {
    return jsonError(e);
  }
}
