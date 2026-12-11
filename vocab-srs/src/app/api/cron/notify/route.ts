import { NextResponse, type NextRequest } from "next/server";
import { timingSafeEqual } from "crypto";
import { jsonError } from "@/lib/auth";
import { db, type PushSub } from "@/lib/db";
import { pushConfigured, sendToSubs } from "@/lib/push";
import { dueSummary } from "@/lib/queue";
import { hourIn } from "@/lib/time";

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
 * Called by a scheduler (Vercel Cron daily, or cron-job.org hourly).
 * For each user with a device registered: sends a reminder when the current hour (in that user's
 * time zone) is one of their notification hours and something is due. `?force=1` skips the hour check.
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
        if (!force && !settings.notifyHours.includes(hourIn(settings.timezone))) return "not this hour";
        const due = await dueSummary(userId, settings);
        if (due.total === 0) return "nothing due";
        const parts = [];
        if (due.review) parts.push(`${due.review} thẻ cần ôn`);
        if (due.new) parts.push(`${due.new} thẻ mới`);
        const r = await sendToSubs(subs, {
          title: "Đến giờ ôn từ vựng 📚",
          body: `Bạn có ${parts.join(" và ")}. Chỉ mất vài phút thôi!`,
          url: "/review",
        });
        return `sent ${r.sent}`;
      }),
    );
    const tally: Record<string, number> = {};
    for (const r of results) tally[r] = (tally[r] ?? 0) + 1;
    return NextResponse.json({ users: byUser.size, results: tally });
  } catch (e) {
    return jsonError(e);
  }
}
