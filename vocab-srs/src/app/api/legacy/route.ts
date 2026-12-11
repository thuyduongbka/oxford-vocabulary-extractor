import { timingSafeEqual } from "crypto";
import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";

/** GET: is there data from the single-user version waiting for an owner? */
export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const available = Boolean(process.env.APP_PASSWORD) && (await db().hasLegacyData());
    return NextResponse.json({ available });
  } catch (e) {
    return jsonError(e);
  }
}

/** POST { password }: the old APP_PASSWORD proves this person owned the single-user app. */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const expected = process.env.APP_PASSWORD;
    if (!expected) return NextResponse.json({ error: "Không có dữ liệu cũ để nhận" }, { status: 400 });
    const { password } = (await req.json().catch(() => ({}))) as { password?: string };
    const a = Buffer.from(password ?? "");
    const b = Buffer.from(expected);
    if (a.length !== b.length || !timingSafeEqual(a, b)) {
      return NextResponse.json({ error: "Sai mật khẩu cũ" }, { status: 403 });
    }
    const words = await db().claimLegacyData(userId);
    return NextResponse.json({ words });
  } catch (e) {
    return jsonError(e);
  }
}
