import { NextResponse, type NextRequest } from "next/server";
import { jsonError } from "@/lib/auth";
import { db } from "@/lib/db";
import { buildReport } from "@/lib/report";

const RANGES = [7, 30, 90];

/** GET: the study report behind a shared link. No login: the secret token is the permission. */
export async function GET(req: NextRequest, ctx: RouteContext<"/api/shared-report/[token]">) {
  try {
    const { token } = await ctx.params;
    const store = db();
    const userId = /^[\w-]{16,64}$/.test(token) ? await store.reportShareUser(token) : null;
    if (!userId) {
      return NextResponse.json({ error: "Link này không còn dùng được. Hãy xin người gửi link mới." }, { status: 404 });
    }
    const asked = Number(req.nextUrl.searchParams.get("days"));
    const days = RANGES.includes(asked) ? asked : 30;
    const settings = await store.getSettings(userId);
    return NextResponse.json(await buildReport(userId, settings, days));
  } catch (e) {
    return jsonError(e);
  }
}
