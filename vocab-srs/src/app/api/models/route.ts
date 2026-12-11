import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { envKey, listModels } from "@/lib/llm";
import type { Provider } from "@/lib/types";

/** Lists a provider's models, with a key typed in the form or a saved one (by id). Doubles as a key check. */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { provider, apiKey, keyId } = (await req.json()) as { provider: Provider; apiKey?: string; keyId?: string };
    if (!["anthropic", "openai", "gemini"].includes(provider)) {
      return NextResponse.json({ error: "provider không hợp lệ" }, { status: 400 });
    }
    let key = apiKey?.trim();
    if (!key && keyId) {
      const saved = (await db().getSettings(userId)).aiKeys.find((k) => k.id === keyId);
      if (saved?.provider === provider) key = saved.key;
    }
    key ||= envKey(provider);
    if (!key) return NextResponse.json({ error: "Dán API key trước đã." }, { status: 400 });
    return NextResponse.json({ models: await listModels(provider, key) });
  } catch (e) {
    return jsonError(e, 400);
  }
}
