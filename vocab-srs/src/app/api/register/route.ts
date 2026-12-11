import { NextResponse, type NextRequest } from "next/server";
import { hashPassword, jsonError, normalizeEmail, setSession } from "@/lib/auth";
import { db, EmailTakenError } from "@/lib/db";

/** POST { email, password }: create an account and log in. */
export async function POST(req: NextRequest) {
  try {
    const body = (await req.json().catch(() => ({}))) as { email?: string; password?: string };
    const email = normalizeEmail(body.email ?? "");
    const password = body.password ?? "";
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 200) {
      return NextResponse.json({ error: "Email không hợp lệ" }, { status: 400 });
    }
    if (password.length < 8 || password.length > 200) {
      return NextResponse.json({ error: "Mật khẩu cần ít nhất 8 ký tự" }, { status: 400 });
    }
    const user = {
      id: crypto.randomUUID(),
      email,
      password_hash: await hashPassword(password),
      created_at: new Date().toISOString(),
    };
    await db().createUser(user);
    const res = NextResponse.json({ ok: true });
    setSession(res, user.id);
    return res;
  } catch (e) {
    return jsonError(e, e instanceof EmailTakenError ? 409 : 500);
  }
}
