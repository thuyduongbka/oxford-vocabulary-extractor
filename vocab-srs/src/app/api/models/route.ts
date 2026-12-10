import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireAuth } from "@/lib/auth";
import { db } from "@/lib/db";
import { listModels, resolveKey } from "@/lib/llm";
import type { Provider } from "@/lib/types";

/** Lists the models available for a provider, using a key typed in the form or the saved one. */
export async function POST(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const { provider, apiKey } = (await req.json()) as { provider: Provider; apiKey?: string };
    if (!["anthropic", "openai", "gemini"].includes(provider)) {
      return NextResponse.json({ error: "provider không hợp lệ" }, { status: 400 });
    }
    const key = apiKey?.trim() || resolveKey(await db().getSettings(), provider);
    return NextResponse.json({ models: await listModels(provider, key) });
  } catch (e) {
    return jsonError(e, 400);
  }
}
