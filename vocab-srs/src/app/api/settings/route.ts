import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db, usingSupabase } from "@/lib/db";
import { envKey } from "@/lib/llm";
import { pushConfigured } from "@/lib/push";
import { formatTime, parseTime } from "@/lib/time";
import { WORD_INTERVALS, WORD_STYLES } from "@/lib/options";
import type { Provider, PublicSettings, Settings, WordStyle } from "@/lib/types";

const PROVIDERS: Provider[] = ["anthropic", "openai", "gemini"];

function toPublic(s: Settings): PublicSettings {
  const { keys, ...rest } = s;
  const keyStatus = {} as PublicSettings["keyStatus"];
  for (const p of PROVIDERS) {
    const k = keys[p] || envKey(p) || "";
    keyStatus[p] = { set: Boolean(k), hint: k ? `…${k.slice(-4)}` : "", fromEnv: !keys[p] && Boolean(envKey(p)) };
  }
  return { ...rest, keyStatus };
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
  provider?: Provider;
  models?: Partial<Record<Provider, string>>;
  /** string = set new key, null = remove saved key, missing = keep */
  keys?: Partial<Record<Provider, string | null>>;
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
    if (patch.provider && PROVIDERS.includes(patch.provider)) s.provider = patch.provider;
    for (const p of PROVIDERS) {
      const m = patch.models?.[p];
      if (typeof m === "string") s.models[p] = m.trim();
      const k = patch.keys?.[p];
      if (k === null) delete s.keys[p];
      else if (typeof k === "string" && k.trim()) s.keys[p] = k.trim();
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
