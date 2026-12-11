import { NextResponse, type NextRequest } from "next/server";
import { clearSession, jsonError, normalizeEmail, setSession, verifyPassword } from "@/lib/auth";
import { db } from "@/lib/db";

/** POST { email, password }: log in. */
export async function POST(req: NextRequest) {
  try {
    const { email, password } = (await req.json().catch(() => ({}))) as { email?: string; password?: string };
    if (!email || !password) return NextResponse.json({ error: "Nhập email và mật khẩu" }, { status: 400 });
    const user = await db().findUserByEmail(normalizeEmail(email));
    if (!user || !(await verifyPassword(password, user.password_hash))) {
      return NextResponse.json({ error: "Sai email hoặc mật khẩu" }, { status: 401 });
    }
    const res = NextResponse.json({ ok: true });
    setSession(res, user.id);
    return res;
  } catch (e) {
    return jsonError(e);
  }
}

/** DELETE: log out. */
export async function DELETE() {
  const res = NextResponse.json({ ok: true });
  clearSession(res);
  return res;
}
