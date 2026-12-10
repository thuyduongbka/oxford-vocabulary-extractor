import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireAuth } from "@/lib/auth";
import { db } from "@/lib/db";
import { dueSummary } from "@/lib/queue";

export async function GET(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const store = db();
    const settings = await store.getSettings();
    const [summary, words] = await Promise.all([dueSummary(settings), store.listWords()]);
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
