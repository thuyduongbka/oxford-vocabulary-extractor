import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireAuth } from "@/lib/auth";
import { db } from "@/lib/db";
import { newCardsForWord } from "@/lib/srs";
import { AnalysisSchema, type Word } from "@/lib/types";

export async function GET(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    return NextResponse.json({ words: await db().listWords() });
  } catch (e) {
    return jsonError(e);
  }
}

export async function POST(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const body = (await req.json()) as {
      phrase?: string;
      analysis?: unknown;
      context?: string;
      source_url?: string;
    };
    const phrase = body.phrase?.trim();
    const analysis = AnalysisSchema.safeParse(body.analysis);
    if (!phrase || !analysis.success) {
      return NextResponse.json({ error: "Thiếu cụm từ hoặc dữ liệu phân tích" }, { status: 400 });
    }
    let source: string | null = body.source_url?.trim() || null;
    if (source && !/^https?:\/\//i.test(source)) source = null;

    const now = new Date();
    const word: Word = {
      id: crypto.randomUUID(),
      phrase,
      analysis: analysis.data,
      context: body.context?.trim() || null,
      source_url: source,
      created_at: now.toISOString(),
    };
    await db().insertWord(word, newCardsForWord(word.id, now));
    return NextResponse.json({ word });
  } catch (e) {
    return jsonError(e);
  }
}
