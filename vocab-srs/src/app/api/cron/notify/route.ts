import { NextResponse, type NextRequest } from "next/server";
import { timingSafeEqual } from "crypto";
import { jsonError } from "@/lib/auth";
import { db } from "@/lib/db";
import { pushConfigured, sendToAll } from "@/lib/push";
import { dueSummary } from "@/lib/queue";
import { hourIn } from "@/lib/time";

export const maxDuration = 30;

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
 * Sends a reminder when the current hour (in the user's time zone) is one of the
 * chosen notification hours and something is due. `?force=1` skips the hour check.
 */
export async function GET(req: NextRequest) {
  if (!authorized(req)) return NextResponse.json({ error: "unauthorized" }, { status: 401 });
  try {
    if (!pushConfigured()) return NextResponse.json({ skipped: "push not configured" });
    const settings = await db().getSettings();
    const hour = hourIn(settings.timezone);
    const force = req.nextUrl.searchParams.get("force") === "1";
    if (!force && !settings.notifyHours.includes(hour)) {
      return NextResponse.json({ skipped: `hour ${hour} not in ${settings.notifyHours.join(",")}` });
    }
    const due = await dueSummary(settings);
    if (due.total === 0) return NextResponse.json({ skipped: "nothing due" });

    const parts = [];
    if (due.review) parts.push(`${due.review} thẻ cần ôn`);
    if (due.new) parts.push(`${due.new} thẻ mới`);
    const result = await sendToAll({
      title: "Đến giờ ôn từ vựng 📚",
      body: `Bạn có ${parts.join(" và ")}. Chỉ mất vài phút thôi!`,
      url: "/review",
    });
    return NextResponse.json({ ...result, due });
  } catch (e) {
    return jsonError(e);
  }
}
