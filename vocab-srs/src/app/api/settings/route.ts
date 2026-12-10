import { NextResponse, type NextRequest } from "next/server";
import { authDisabled, jsonError, requireAuth } from "@/lib/auth";
import { db, usingSupabase } from "@/lib/db";
import { envKey } from "@/lib/llm";
import { pushConfigured } from "@/lib/push";
import type { Provider, PublicSettings, Settings } from "@/lib/types";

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
    authDisabled: authDisabled(),
  };
}

export async function GET(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    return NextResponse.json({ settings: toPublic(await db().getSettings()), env: env() });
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
  notifyHours?: number[];
  timezone?: string;
}

export async function POST(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const patch = (await req.json()) as SettingsPatch;
    const s = await db().getSettings();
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
    if (Array.isArray(patch.notifyHours)) {
      s.notifyHours = [...new Set(patch.notifyHours.map(Number).filter((h) => Number.isInteger(h) && h >= 0 && h <= 23))].sort(
        (a, b) => a - b,
      );
    }
    if (typeof patch.timezone === "string" && patch.timezone.trim()) {
      try {
        new Intl.DateTimeFormat("en-US", { timeZone: patch.timezone.trim() });
        s.timezone = patch.timezone.trim();
      } catch {
        return NextResponse.json({ error: "Múi giờ không hợp lệ" }, { status: 400 });
      }
    }
    await db().saveSettings(s);
    return NextResponse.json({ settings: toPublic(s), env: env() });
  } catch (e) {
    return jsonError(e);
  }
}
