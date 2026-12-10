"use client";

/** fetch wrapper for our API: JSON in/out, redirects to /login on 401, throws with the server's message. */
export async function api<T = unknown>(url: string, init?: { method?: string; body?: unknown }): Promise<T> {
  const res = await fetch(url, {
    method: init?.method ?? (init?.body !== undefined ? "POST" : "GET"),
    headers: init?.body !== undefined ? { "Content-Type": "application/json" } : undefined,
    body: init?.body !== undefined ? JSON.stringify(init.body) : undefined,
    cache: "no-store",
  });
  const data = await res.json().catch(() => ({}));
  if (res.status === 401 && !url.startsWith("/api/login")) {
    if (typeof window !== "undefined" && !location.pathname.startsWith("/login")) {
      // eslint-disable-next-line @next/next/no-location-assign-relative-destination
      location.href = `/login?next=${encodeURIComponent(location.pathname + location.search)}`;
    }
  }
  if (!res.ok) throw new Error((data as { error?: string }).error || `Lỗi ${res.status}`);
  return data as T;
}

let voice: SpeechSynthesisVoice | null | undefined;

/** Read English text aloud with the browser's built-in voices. */
export function speak(text: string, rate = 0.95) {
  if (typeof window === "undefined" || !("speechSynthesis" in window)) return;
  const synth = window.speechSynthesis;
  if (voice === undefined || voice === null) {
    const voices = synth.getVoices();
    voice =
      voices.find((v) => v.lang === "en-US" && /natural|google|samantha|aria|jenny/i.test(v.name)) ??
      voices.find((v) => v.lang === "en-US") ??
      voices.find((v) => v.lang.startsWith("en")) ??
      null;
  }
  synth.cancel();
  const u = new SpeechSynthesisUtterance(text);
  u.lang = "en-US";
  u.rate = rate;
  if (voice) u.voice = voice;
  synth.speak(u);
}

/** Extract a YouTube link + timestamp label if the user pasted one. */
export function youtubeLabel(url: string | null): string | null {
  if (!url) return null;
  try {
    const u = new URL(url);
    if (!/youtube\.com|youtu\.be/.test(u.hostname)) return "Nguồn";
    const t = u.searchParams.get("t");
    if (!t) return "Xem video";
    const sec = parseInt(t, 10);
    if (Number.isNaN(sec)) return "Xem video";
    return `Xem video tại ${Math.floor(sec / 60)}:${String(sec % 60).padStart(2, "0")}`;
  } catch {
    return null;
  }
}
