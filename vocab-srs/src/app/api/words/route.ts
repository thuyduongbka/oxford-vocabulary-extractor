import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { AlreadySavedError, db } from "@/lib/db";
import { newCardsForWord } from "@/lib/srs";
import { AnalysisSchema, type SharedWord } from "@/lib/types";

export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    return NextResponse.json({ words: await db().listWords(userId) });
  } catch (e) {
    return jsonError(e);
  }
}

/**
 * POST { phrase?, analysis?, sharedId?, context?, source_url? }: add a phrase to my notebook.
 * The analysis is stored once per phrase; if it already exists (sharedId given, or same phrase)
 * only a reference is added, so sharing a word never duplicates its analysis.
 */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const body = (await req.json()) as {
      phrase?: string;
      analysis?: unknown;
      sharedId?: string;
      context?: string;
      source_url?: string;
    };
    const store = db();
    const parsed = body.analysis === undefined ? null : AnalysisSchema.safeParse(body.analysis);
    if (parsed && !parsed.success) return NextResponse.json({ error: "Dữ liệu phân tích không hợp lệ" }, { status: 400 });
    const analysis = parsed?.data ?? null;
    const now = new Date();

    let shared: SharedWord | null = null;
    if (body.sharedId) {
      shared = await store.getSharedWord(body.sharedId);
      if (!shared) return NextResponse.json({ error: "Không tìm thấy từ này" }, { status: 404 });
    } else {
      const phrase = body.phrase?.trim();
      if (!phrase || !analysis) {
        return NextResponse.json({ error: "Thiếu cụm từ hoặc dữ liệu phân tích" }, { status: 400 });
      }
      shared =
        (await store.findSharedByPhrase(phrase)) ??
        (await store.insertSharedWord({
          id: crypto.randomUUID(),
          phrase: phrase.slice(0, 200),
          // the context explanation belongs to this user, not to the shared analysis
          analysis: { ...analysis, context_meaning_vi: "" },
          created_by: userId,
          created_at: now.toISOString(),
        }));
    }

    let source: string | null = body.source_url?.trim() || null;
    if (source && !/^https?:\/\//i.test(source)) source = null;
    await store.addToNotebook(
      {
        id: crypto.randomUUID(),
        user_id: userId,
        word_id: shared.id,
        context: body.context?.trim().slice(0, 1000) || null,
        source_url: source,
        context_meaning_vi: analysis?.context_meaning_vi?.trim() || null,
        created_at: now.toISOString(),
      },
      newCardsForWord(userId, shared.id, now),
    );
    return NextResponse.json({ id: shared.id });
  } catch (e) {
    return jsonError(e, e instanceof AlreadySavedError ? 409 : 500);
  }
}
