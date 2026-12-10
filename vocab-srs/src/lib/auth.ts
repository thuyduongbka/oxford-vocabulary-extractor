import "server-only";
import { createHmac, timingSafeEqual } from "crypto";
import { NextResponse, type NextRequest } from "next/server";

export const AUTH_COOKIE = "vs_auth";

function expectedToken(): string | null {
  const pw = process.env.APP_PASSWORD;
  if (!pw) return null;
  return createHmac("sha256", pw).update("vocab-srs-v1").digest("hex");
}

export function tokenForPassword(password: string): string | null {
  const expected = expectedToken();
  if (!expected) return null;
  const given = createHmac("sha256", password).update("vocab-srs-v1").digest("hex");
  return safeEqual(given, expected) ? expected : null;
}

function safeEqual(a: string, b: string) {
  const ba = Buffer.from(a);
  const bb = Buffer.from(b);
  return ba.length === bb.length && timingSafeEqual(ba, bb);
}

/** True when no password is configured and we are running locally (dev convenience). */
export function authDisabled() {
  return !process.env.APP_PASSWORD && !process.env.VERCEL && process.env.NODE_ENV !== "production";
}

export function isAuthed(req: NextRequest): boolean {
  if (authDisabled()) return true;
  const expected = expectedToken();
  if (!expected) return false; // deployed without APP_PASSWORD: lock everything
  const got = req.cookies.get(AUTH_COOKIE)?.value ?? "";
  return safeEqual(got, expected);
}

/** Returns a 401 response when the request is not logged in, otherwise null. */
export function requireAuth(req: NextRequest): NextResponse | null {
  if (isAuthed(req)) return null;
  const msg = process.env.APP_PASSWORD
    ? "Chưa đăng nhập"
    : "Server chưa đặt APP_PASSWORD — hãy thêm biến môi trường này rồi deploy lại.";
  return NextResponse.json({ error: msg }, { status: 401 });
}

export function jsonError(e: unknown, status = 500) {
  const message = e instanceof Error ? e.message : String(e);
  return NextResponse.json({ error: message }, { status });
}
