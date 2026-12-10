import { NextResponse, type NextRequest } from "next/server";
import { AUTH_COOKIE, authDisabled, tokenForPassword } from "@/lib/auth";

export async function POST(req: NextRequest) {
  if (authDisabled()) return NextResponse.json({ ok: true });
  if (!process.env.APP_PASSWORD) {
    return NextResponse.json(
      { error: "Server chưa đặt APP_PASSWORD — thêm biến môi trường này rồi deploy lại." },
      { status: 500 },
    );
  }
  const { password } = (await req.json().catch(() => ({}))) as { password?: string };
  const token = tokenForPassword(password ?? "");
  if (!token) return NextResponse.json({ error: "Sai mật khẩu" }, { status: 401 });
  const res = NextResponse.json({ ok: true });
  res.cookies.set(AUTH_COOKIE, token, {
    httpOnly: true,
    secure: process.env.NODE_ENV === "production",
    sameSite: "lax",
    path: "/",
    maxAge: 60 * 60 * 24 * 365,
  });
  return res;
}

export async function DELETE() {
  const res = NextResponse.json({ ok: true });
  res.cookies.delete(AUTH_COOKIE);
  return res;
}
