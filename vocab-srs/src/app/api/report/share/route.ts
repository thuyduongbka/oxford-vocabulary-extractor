import { randomBytes } from "crypto";
import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";

/** GET: my report link's token, or null when sharing is off. */
export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    return NextResponse.json({ token: await db().getReportShare(userId) });
  } catch (e) {
    return jsonError(e);
  }
}

/** POST: make a new report link; any old link stops working. */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const token = randomBytes(18).toString("base64url");
    await db().setReportShare(userId, token);
    return NextResponse.json({ token });
  } catch (e) {
    return jsonError(e);
  }
}

/** DELETE: turn the report link off. */
export async function DELETE(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    await db().setReportShare(userId, null);
    return NextResponse.json({ token: null });
  } catch (e) {
    return jsonError(e);
  }
}
