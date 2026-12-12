"use client";

import Link from "next/link";
import { useRouter } from "next/navigation";
import { useEffect, useState } from "react";
import { api } from "@/lib/client";

interface Stats {
  summary: { review: number; new: number; total: number; reviewedToday: number };
  totalWords: number;
  recent: { id: string; phrase: string; meaning_vi: string }[];
}

export default function HomePage() {
  const router = useRouter();
  const [stats, setStats] = useState<Stats | null>(null);
  const [error, setError] = useState("");
  const [q, setQ] = useState("");

  useEffect(() => {
    api<Stats>("/api/stats").then(setStats).catch((e) => setError(e.message));
  }, []);

  const s = stats?.summary;

  return (
    <div className="space-y-5">
      <form
        className="card space-y-3"
        onSubmit={(e) => {
          e.preventDefault();
          if (q.trim()) router.push(`/add?q=${encodeURIComponent(q.trim())}`);
        }}
      >
        <label htmlFor="quick" className="block font-semibold">
          Vừa nghe được từ hay?
        </label>
        <div className="flex gap-2">
          <input
            id="quick"
            className="input"
            placeholder='vd: "follow in the footsteps of"'
            value={q}
            onChange={(e) => setQ(e.target.value)}
            autoComplete="off"
            autoCapitalize="none"
          />
          <button className="btn-primary shrink-0" disabled={!q.trim()}>
            Phân tích
          </button>
        </div>
      </form>

      {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}

      <section className="card flex items-center justify-between gap-4">
        <div>
          <p className="text-sm text-slate-500">Cần ôn hôm nay</p>
          <p className="text-4xl font-bold text-slate-900">{s ? s.total : "–"}</p>
          {s && (
            <p className="text-sm text-slate-500">
              {s.review} thẻ ôn · {s.new} thẻ mới · đã làm {s.reviewedToday} hôm nay
            </p>
          )}
        </div>
        <Link
          href="/review"
          className={`btn-primary px-6 py-3 text-lg ${s && s.total === 0 ? "pointer-events-none opacity-50" : ""}`}
        >
          Ôn ngay
        </Link>
      </section>

      {stats && stats.totalWords > 0 && (
        <Link href="/report" className="card flex items-center justify-between py-3 hover:bg-slate-50">
          <span className="font-medium">📊 Báo cáo học tập</span>
          <span className="text-sm text-slate-500">Chuỗi ngày, tỉ lệ nhớ, từ hay quên →</span>
        </Link>
      )}

      {s && s.total === 0 && stats!.totalWords > 0 && (
        <p className="text-center text-slate-500">🎉 Xong hết rồi! Quay lại sau nhé.</p>
      )}

      {stats && stats.totalWords === 0 && (
        <div className="card space-y-2 text-slate-600">
          <p className="font-semibold text-slate-900">Bắt đầu thế nào?</p>
          <ol className="list-decimal space-y-1 pl-5">
            <li>Vào <b>Cài đặt</b>, chọn Claude / ChatGPT / Gemini rồi dán API key.</li>
            <li>Gặp từ hay khi xem YouTube thì dán vào ô phía trên.</li>
            <li>Bật thông báo để được nhắc ôn mỗi ngày.</li>
          </ol>
        </div>
      )}

      {stats && stats.recent.length > 0 && (
        <section className="space-y-2">
          <div className="flex items-baseline justify-between">
            <h2 className="font-semibold">Mới thêm</h2>
            <Link href="/words" className="text-sm font-medium text-indigo-600">
              Tất cả ({stats.totalWords}) →
            </Link>
          </div>
          <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
            {stats.recent.map((w) => (
              <li key={w.id}>
                <Link href={`/words/${w.id}`} className="block px-4 py-3 hover:bg-slate-50">
                  <p className="font-medium">{w.phrase}</p>
                  <p className="truncate text-sm text-slate-500">{w.meaning_vi}</p>
                </Link>
              </li>
            ))}
          </ul>
        </section>
      )}
    </div>
  );
}
