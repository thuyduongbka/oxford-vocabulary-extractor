import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireAuth } from "@/lib/auth";
import { db } from "@/lib/db";
import { analyzePhrase } from "@/lib/llm";

export const maxDuration = 60;

export async function POST(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const { phrase, context } = (await req.json()) as { phrase?: string; context?: string };
    const p = phrase?.trim();
    if (!p) return NextResponse.json({ error: "Hãy nhập từ hoặc cụm từ" }, { status: 400 });
    if (p.length > 200) return NextResponse.json({ error: "Cụm từ quá dài (tối đa 200 ký tự)" }, { status: 400 });
    const store = db();
    const [settings, existing] = await Promise.all([store.getSettings(), store.findWordByPhrase(p)]);
    const analysis = await analyzePhrase(settings, p, context?.slice(0, 1000));
    return NextResponse.json({ analysis, existingId: existing?.id ?? null });
  } catch (e) {
    return jsonError(e, 502);
  }
}
