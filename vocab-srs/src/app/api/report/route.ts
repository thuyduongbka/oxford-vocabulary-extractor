import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { buildReport } from "@/lib/report";

const RANGES = [7, 30, 90];

export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const asked = Number(req.nextUrl.searchParams.get("days"));
    const days = RANGES.includes(asked) ? asked : 30;
    const settings = await db().getSettings(userId);
    return NextResponse.json(await buildReport(userId, settings, days));
  } catch (e) {
    return jsonError(e);
  }
}
