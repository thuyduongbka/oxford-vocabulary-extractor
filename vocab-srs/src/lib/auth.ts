import "server-only";
import { createHash, createHmac, randomBytes, scrypt, timingSafeEqual } from "crypto";
import { promisify } from "util";
import { NextResponse, type NextRequest } from "next/server";

export const AUTH_COOKIE = "vs_session";
const SESSION_DAYS = 180;

const scryptAsync = promisify(scrypt) as (pw: string, salt: Buffer, len: number) => Promise<Buffer>;

function safeEqual(a: Buffer | string, b: Buffer | string) {
  const ba = Buffer.isBuffer(a) ? a : Buffer.from(a);
  const bb = Buffer.isBuffer(b) ? b : Buffer.from(b);
  return ba.length === bb.length && timingSafeEqual(ba, bb);
}

// ---------- passwords ----------

export async function hashPassword(password: string): Promise<string> {
  const salt = randomBytes(16);
  const hash = await scryptAsync(password, salt, 64);
  return `scrypt$${salt.toString("hex")}$${hash.toString("hex")}`;
}

export async function verifyPassword(password: string, stored: string): Promise<boolean> {
  const [algo, saltHex, hashHex] = stored.split("$");
  if (algo !== "scrypt" || !saltHex || !hashHex) return false;
  const hash = await scryptAsync(password, Buffer.from(saltHex, "hex"), 64);
  return safeEqual(hash, Buffer.from(hashHex, "hex"));
}

// ---------- session cookie: "<userId>.<expiresUnix>.<hmac>" ----------

function sessionSecret(): string {
  if (process.env.SESSION_SECRET) return process.env.SESSION_SECRET;
  // The service-role key is already the most sensitive secret on the server, so deriving from it
  // avoids one more environment variable without weakening anything.
  if (process.env.SUPABASE_SERVICE_ROLE_KEY) {
    return createHash("sha256").update(`vocab-srs-session:${process.env.SUPABASE_SERVICE_ROLE_KEY}`).digest("hex");
  }
  if (process.env.VERCEL || process.env.NODE_ENV === "production") {
    throw new Error("Server chưa có SESSION_SECRET hoặc SUPABASE_SERVICE_ROLE_KEY.");
  }
  return "local-dev-only-secret";
}

function sign(payload: string) {
  return createHmac("sha256", sessionSecret()).update(payload).digest("base64url");
}

export function setSession(res: NextResponse, userId: string) {
  const exp = Math.floor(Date.now() / 1000) + SESSION_DAYS * 86400;
  const payload = `${userId}.${exp}`;
  res.cookies.set(AUTH_COOKIE, `${payload}.${sign(payload)}`, {
    httpOnly: true,
    secure: process.env.NODE_ENV === "production",
    sameSite: "lax",
    path: "/",
    maxAge: SESSION_DAYS * 86400,
  });
}

export function clearSession(res: NextResponse) {
  res.cookies.delete(AUTH_COOKIE);
}

export function sessionUserId(req: NextRequest): string | null {
  const raw = req.cookies.get(AUTH_COOKIE)?.value;
  if (!raw) return null;
  const parts = raw.split(".");
  if (parts.length !== 3) return null;
  const [userId, exp, sig] = parts;
  if (!safeEqual(sig, sign(`${userId}.${exp}`))) return null;
  if (Number(exp) * 1000 < Date.now()) return null;
  return userId;
}

/** Returns the logged-in user's id, or a 401 response. */
export function requireUser(req: NextRequest): string | NextResponse {
  const id = sessionUserId(req);
  return id ?? NextResponse.json({ error: "Chưa đăng nhập" }, { status: 401 });
}

export function normalizeEmail(email: string) {
  return email.trim().toLowerCase();
}

export function jsonError(e: unknown, status = 500) {
  const message = e instanceof Error ? e.message : String(e);
  return NextResponse.json({ error: message }, { status });
}
