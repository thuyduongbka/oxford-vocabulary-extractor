"use client";

import { useEffect, useState } from "react";
import { RangeSwitch, ReportView } from "@/components/ReportView";
import { api } from "@/lib/client";
import type { Report } from "@/lib/report";

export default function ReportPage() {
  const [days, setDays] = useState(30);
  const [report, setReport] = useState<Report | null>(null);
  const [error, setError] = useState("");

  useEffect(() => {
    let live = true;
    api<Report>(`/api/report?days=${days}`)
      .then((r) => live && setReport(r))
      .catch((e) => live && setError(e.message));
    return () => {
      live = false;
    };
  }, [days]);

  const r = report?.days === days ? report : null;

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <h1 className="text-xl font-bold">Báo cáo học tập</h1>
        <RangeSwitch days={days} onChange={setDays} />
      </div>

      <SharePanel />

      {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}
      {!r && !error && <p className="text-slate-500">Đang tải…</p>}
      {r && (
        <ReportView r={r} linkWords onLearnerSaved={(learner) => setReport((x) => (x ? { ...x, learner } : x))} />
      )}
    </div>
  );
}

/** Turn the read-only report link on or off, and send it. */
function SharePanel() {
  // undefined: loading; null: sharing is off
  const [token, setToken] = useState<string | null | undefined>(undefined);
  const [open, setOpen] = useState(false);
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState("");

  useEffect(() => {
    api<{ token: string | null }>("/api/report/share")
      .then((r) => setToken(r.token))
      .catch(() => setToken(null));
  }, []);

  const url = token ? `${typeof location === "undefined" ? "" : location.origin}/r/${token}` : "";

  async function change(method: "POST" | "DELETE") {
    setBusy(true);
    setMsg("");
    try {
      const r = await api<{ token: string | null }>("/api/report/share", { method });
      setToken(r.token);
      setOpen(true);
      if (method === "POST" && token) setMsg("Đã tạo link mới. Link cũ không còn mở được.");
    } catch (e) {
      setMsg((e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  async function send() {
    try {
      if (navigator.share) {
        await navigator.share({ title: "Báo cáo học tập", text: "Báo cáo học từ vựng của mình trong Sổ từ vựng", url });
        return;
      }
      await navigator.clipboard.writeText(url);
      setMsg("Đã copy link");
    } catch (e) {
      if ((e as Error).name !== "AbortError") setMsg("Không mở được, hãy copy link ở trên.");
    }
  }

  if (!open) {
    return (
      <button className="btn-ghost w-full text-sm" disabled={token === undefined} onClick={() => setOpen(true)}>
        🔗 Chia sẻ báo cáo{token ? " · đang bật" : ""}
      </button>
    );
  }

  return (
    <section className="card space-y-3">
      <div className="flex items-center justify-between">
        <h2 className="font-semibold">Chia sẻ báo cáo</h2>
        <button className="text-sm text-slate-500" onClick={() => setOpen(false)}>
          Đóng
        </button>
      </div>
      {token ? (
        <>
          <p className="text-sm text-slate-600">
            Ai có link này đều xem được báo cáo (chỉ xem, không cần đăng nhập), kể cả danh sách từ hay quên. Báo cáo luôn là số
            liệu mới nhất.
          </p>
          <input className="input text-sm" readOnly value={url} onFocus={(e) => e.target.select()} />
          <div className="flex flex-wrap gap-2">
            <button className="btn-primary text-sm" onClick={send}>
              Gửi link
            </button>
            <button className="btn-ghost text-sm" onClick={() => change("POST")} disabled={busy}>
              Tạo link mới
            </button>
            <button className="btn-ghost text-sm text-red-600" onClick={() => change("DELETE")} disabled={busy}>
              Tắt chia sẻ
            </button>
          </div>
        </>
      ) : (
        <>
          <p className="text-sm text-slate-600">
            Tạo một link bí mật để bạn bè, thầy cô hoặc phụ huynh xem báo cáo học tập của bạn mà không cần đăng nhập. Bạn tắt
            được bất cứ lúc nào.
          </p>
          <button className="btn-primary text-sm" onClick={() => change("POST")} disabled={busy}>
            {busy ? "Đang tạo…" : "Tạo link chia sẻ"}
          </button>
        </>
      )}
      {msg && <p className="text-sm text-slate-600">{msg}</p>}
    </section>
  );
}
