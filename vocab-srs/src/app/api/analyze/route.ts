import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { analyzePhrase } from "@/lib/llm";

export const maxDuration = 60;

/**
 * POST { phrase, context?, force? }
 * If someone already saved this phrase, its analysis is returned at once (no AI call, no key needed)
 * unless `force` asks for a fresh one, e.g. to explain the user's own context sentence.
 */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { phrase, context, force } = (await req.json()) as { phrase?: string; context?: string; force?: boolean };
    const p = phrase?.trim();
    if (!p) return NextResponse.json({ error: "Hãy nhập từ hoặc cụm từ" }, { status: 400 });
    if (p.length > 200) return NextResponse.json({ error: "Cụm từ quá dài (tối đa 200 ký tự)" }, { status: 400 });
    const store = db();
    const shared = await store.findSharedByPhrase(p);
    const inNotebook = shared ? Boolean(await store.getWord(userId, shared.id)) : false;
    if (shared && !force) {
      return NextResponse.json({
        analysis: { ...shared.analysis, context_meaning_vi: "" },
        sharedId: shared.id,
        inNotebook,
        reused: true,
      });
    }
    const [settings, decks] = await Promise.all([store.getSettings(userId), store.listDecks(userId)]);
    const { analysis, suggestedDecks, corrected, correctionNote } = await analyzePhrase(
      settings,
      p,
      context?.slice(0, 1000),
      decks.map((d) => d.name),
    );
    // a fix that only changes letter case is not worth showing
    if (corrected && corrected.toLowerCase() !== p.toLowerCase()) {
      // the corrected phrase may already be stored, or already be in this notebook
      const same = await store.findSharedByPhrase(corrected);
      return NextResponse.json({
        analysis,
        suggestedDecks,
        sharedId: same?.id ?? null,
        inNotebook: same ? Boolean(await store.getWord(userId, same.id)) : false,
        reused: false,
        correction: { from: p, to: corrected, note: correctionNote },
      });
    }
    return NextResponse.json({ analysis, suggestedDecks, sharedId: shared?.id ?? null, inNotebook, reused: false });
  } catch (e) {
    return jsonError(e, 502);
  }
}
