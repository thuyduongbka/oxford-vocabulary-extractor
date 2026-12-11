import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db, usingSupabase } from "@/lib/db";
import { envKey, keyHint } from "@/lib/llm";
import { pushConfigured } from "@/lib/push";
import { formatTime, parseTime } from "@/lib/time";
import { WORD_INTERVALS, WORD_STYLES } from "@/lib/options";
import { MAX_AI_KEYS, type AiKey, type Provider, type PublicSettings, type Settings, type WordStyle } from "@/lib/types";

const PROVIDERS: Provider[] = ["anthropic", "openai", "gemini"];

function toPublic(s: Settings): PublicSettings {
  const { aiKeys, ...rest } = s;
  return {
    ...rest,
    aiKeys: aiKeys.map((k) => ({ id: k.id, provider: k.provider, model: k.model, hint: keyHint(k.key) })),
    envProviders: PROVIDERS.filter((p) => envKey(p)),
  };
}

/**
 * The browser sends the whole list in priority order. A saved key is referred to by id
 * (its secret never leaves the server); a new or replaced key carries `key`.
 */
function applyAiKeys(current: AiKey[], next: AiKeyPatch[]): AiKey[] | string {
  if (next.length > MAX_AI_KEYS) return `Tối đa ${MAX_AI_KEYS} key.`;
  const byId = new Map(current.map((k) => [k.id, k]));
  const out: AiKey[] = [];
  for (const n of next) {
    if (!PROVIDERS.includes(n.provider)) return "Nhà cung cấp AI không hợp lệ.";
    const old = n.id ? byId.get(n.id) : undefined;
    const key = n.key?.trim() || (old && old.provider === n.provider ? old.key : "");
    if (!key) return "Thiếu API key.";
    out.push({ id: old?.id ?? crypto.randomUUID(), provider: n.provider, key, model: (n.model ?? "").trim().slice(0, 100) });
  }
  return out;
}

interface AiKeyPatch {
  id?: string;
  provider: Provider;
  model?: string;
  key?: string;
}

function env() {
  return {
    pushConfigured: pushConfigured(),
    vapidPublicKey: process.env.NEXT_PUBLIC_VAPID_PUBLIC_KEY ?? "",
    usingSupabase: usingSupabase(),
  };
}

export async function GET(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const [settings, user] = await Promise.all([db().getSettings(userId), db().getUser(userId)]);
    return NextResponse.json({ settings: toPublic(settings), env: env(), email: user?.email ?? "" });
  } catch (e) {
    return jsonError(e);
  }
}

interface SettingsPatch {
  aiKeys?: AiKeyPatch[];
  newPerDay?: number;
  notifyTimes?: string[];
  timezone?: string;
  wordEveryHours?: number;
  wordFrom?: string;
  wordTo?: string;
  wordStyles?: string[];
}

export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const patch = (await req.json()) as SettingsPatch;
    const s = await db().getSettings(userId);
    if (Array.isArray(patch.aiKeys)) {
      const keys = applyAiKeys(s.aiKeys, patch.aiKeys);
      if (typeof keys === "string") return NextResponse.json({ error: keys }, { status: 400 });
      s.aiKeys = keys;
    }
    if (typeof patch.newPerDay === "number" && patch.newPerDay >= 0 && patch.newPerDay <= 200) {
      s.newPerDay = Math.round(patch.newPerDay);
    }
    if (Array.isArray(patch.notifyTimes)) {
      const mins = patch.notifyTimes.map((t) => parseTime(String(t))).filter((m): m is number => m !== null);
      s.notifyTimes = [...new Set(mins)].sort((a, b) => a - b).slice(0, 24).map(formatTime);
    }
    if (typeof patch.wordEveryHours === "number" && WORD_INTERVALS.includes(patch.wordEveryHours)) {
      s.wordEveryHours = patch.wordEveryHours;
    }
    if (typeof patch.wordFrom === "string" && parseTime(patch.wordFrom) !== null) s.wordFrom = patch.wordFrom;
    if (typeof patch.wordTo === "string" && parseTime(patch.wordTo) !== null) s.wordTo = patch.wordTo;
    if (Array.isArray(patch.wordStyles)) {
      const ok = WORD_STYLES.map((x) => x.id as WordStyle).filter((id) => patch.wordStyles!.includes(id));
      if (ok.length > 0) s.wordStyles = ok;
    }
    if (typeof patch.timezone === "string" && patch.timezone.trim()) {
      try {
        new Intl.DateTimeFormat("en-US", { timeZone: patch.timezone.trim() });
        s.timezone = patch.timezone.trim();
      } catch {
        return NextResponse.json({ error: "Múi giờ không hợp lệ" }, { status: 400 });
      }
    }
    await db().saveSettings(userId, s);
    return NextResponse.json({ settings: toPublic(s), env: env() });
  } catch (e) {
    return jsonError(e);
  }
}
