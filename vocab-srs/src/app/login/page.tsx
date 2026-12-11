"use client";

import { useSearchParams } from "next/navigation";
import { Suspense, useState } from "react";
import { api } from "@/lib/client";

export default function LoginPage() {
  return (
    <Suspense>
      <LoginForm />
    </Suspense>
  );
}

function LoginForm() {
  const params = useSearchParams();
  const [mode, setMode] = useState<"login" | "register">("login");
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const isRegister = mode === "register";

  async function submit(e: React.FormEvent) {
    e.preventDefault();
    setBusy(true);
    setError("");
    try {
      await api(isRegister ? "/api/register" : "/api/login", { body: { email, password } });
      const next = params.get("next");
      const dest = next && next.startsWith("/") && !next.startsWith("//") ? next : "/";
      // New accounts start in Settings to paste their own AI key.
      // eslint-disable-next-line @next/next/no-location-assign-relative-destination
      location.href = isRegister && dest === "/" ? "/settings?welcome=1" : dest;
    } catch (err) {
      setError((err as Error).message);
      setBusy(false);
    }
  }

  return (
    <main className="flex min-h-dvh items-center justify-center px-4">
      <form onSubmit={submit} className="card w-full max-w-sm space-y-4">
        <div className="flex items-center gap-2">
          <span className="flex h-9 w-9 items-center justify-center rounded-lg bg-indigo-600 text-white">Aa</span>
          <h1 className="text-xl font-bold">Sổ từ vựng</h1>
        </div>

        <div className="grid grid-cols-2 rounded-xl bg-slate-100 p-1 text-sm font-semibold">
          {(["login", "register"] as const).map((m) => (
            <button
              key={m}
              type="button"
              onClick={() => {
                setMode(m);
                setError("");
              }}
              className={`rounded-lg py-1.5 ${mode === m ? "bg-white text-slate-900 shadow-sm" : "text-slate-500"}`}
            >
              {m === "login" ? "Đăng nhập" : "Tạo tài khoản"}
            </button>
          ))}
        </div>

        <input
          type="email"
          className="input"
          placeholder="Email"
          value={email}
          onChange={(e) => setEmail(e.target.value)}
          autoFocus
          autoComplete="email"
          autoCapitalize="none"
        />
        <input
          type="password"
          className="input"
          placeholder={isRegister ? "Mật khẩu (ít nhất 8 ký tự)" : "Mật khẩu"}
          value={password}
          onChange={(e) => setPassword(e.target.value)}
          autoComplete={isRegister ? "new-password" : "current-password"}
          minLength={isRegister ? 8 : undefined}
        />
        {error && <p className="text-sm text-red-600">{error}</p>}
        <button className="btn-primary w-full" disabled={busy || !email || !password}>
          {busy ? "…" : isRegister ? "Tạo tài khoản" : "Đăng nhập"}
        </button>
        {isRegister && (
          <p className="text-xs text-slate-500">
            Sau khi tạo tài khoản, bạn dán API key AI của riêng mình (Gemini có gói miễn phí) trong Cài đặt.
          </p>
        )}
      </form>
    </main>
  );
}
