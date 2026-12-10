import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireAuth } from "@/lib/auth";
import { db } from "@/lib/db";

export async function GET(req: NextRequest, ctx: RouteContext<"/api/words/[id]">) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const { id } = await ctx.params;
    const store = db();
    const word = await store.getWord(id);
    if (!word) return NextResponse.json({ error: "Không tìm thấy" }, { status: 404 });
    const cards = await store.listCardsForWord(id);
    return NextResponse.json({ word, cards });
  } catch (e) {
    return jsonError(e);
  }
}

export async function DELETE(req: NextRequest, ctx: RouteContext<"/api/words/[id]">) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const { id } = await ctx.params;
    await db().deleteWord(id);
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e);
  }
}
