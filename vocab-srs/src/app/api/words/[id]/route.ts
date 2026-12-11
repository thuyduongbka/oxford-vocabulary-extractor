import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";

/** GET: the phrase from my notebook, or (for a shared link) the shared analysis with inNotebook=false. */
export async function GET(req: NextRequest, ctx: RouteContext<"/api/words/[id]">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    const store = db();
    const word = await store.getWord(userId, id);
    if (word) {
      return NextResponse.json({ word, cards: await store.listCardsForWord(userId, id), inNotebook: true });
    }
    const shared = await store.getSharedWord(id);
    if (!shared) return NextResponse.json({ error: "Không tìm thấy" }, { status: 404 });
    return NextResponse.json({
      word: {
        id: shared.id,
        phrase: shared.phrase,
        analysis: { ...shared.analysis, context_meaning_vi: "" },
        context: null,
        source_url: null,
        created_at: shared.created_at,
      },
      cards: [],
      inNotebook: false,
    });
  } catch (e) {
    return jsonError(e);
  }
}

export async function DELETE(req: NextRequest, ctx: RouteContext<"/api/words/[id]">) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { id } = await ctx.params;
    await db().removeFromNotebook(userId, id);
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e);
  }
}
