import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { dueSummary } from "@/lib/queue";

export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const store = db();
    const settings = await store.getSettings(userId);
    const [summary, words] = await Promise.all([dueSummary(userId, settings), store.listWords(userId)]);
    return NextResponse.json({
      summary,
      totalWords: words.length,
      recent: words.slice(0, 5).map((w) => ({ id: w.id, phrase: w.phrase, meaning_vi: w.analysis.meaning_vi })),
      provider: settings.provider,
    });
  } catch (e) {
    return jsonError(e);
  }
}
