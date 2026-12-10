"use client";

import Link from "next/link";
import { useEffect, useMemo, useState } from "react";
import { api } from "@/lib/client";
import type { Word } from "@/lib/types";

export default function WordsPage() {
  const [words, setWords] = useState<Word[] | null>(null);
  const [error, setError] = useState("");
  const [q, setQ] = useState("");

  useEffect(() => {
    api<{ words: Word[] }>("/api/words")
      .then((r) => setWords(r.words))
      .catch((e) => setError(e.message));
  }, []);

  const filtered = useMemo(() => {
    if (!words) return [];
    const s = q.trim().toLowerCase();
    if (!s) return words;
    return words.filter(
      (w) =>
        w.phrase.toLowerCase().includes(s) ||
        w.analysis.headword.toLowerCase().includes(s) ||
        w.analysis.meaning_vi.toLowerCase().includes(s),
    );
  }, [words, q]);

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <h1 className="text-lg font-bold">Từ của tôi {words && <span className="text-slate-400">({words.length})</span>}</h1>
        <Link href="/add" className="btn-primary py-1.5 text-sm">
          + Thêm
        </Link>
      </div>
      <input className="input" placeholder="Tìm theo tiếng Anh hoặc tiếng Việt…" value={q} onChange={(e) => setQ(e.target.value)} />
      {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}
      {!words && !error && <div className="card h-40 animate-pulse" />}
      {words && filtered.length === 0 && <p className="py-8 text-center text-slate-500">{words.length ? "Không tìm thấy." : "Chưa có từ nào."}</p>}
      {filtered.length > 0 && (
        <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
          {filtered.map((w) => (
            <li key={w.id}>
              <Link href={`/words/${w.id}`} className="flex items-center gap-3 px-4 py-3 hover:bg-slate-50">
                <div className="min-w-0 flex-1">
                  <p className="font-medium">{w.analysis.headword || w.phrase}</p>
                  <p className="truncate text-sm text-slate-500">{w.analysis.meaning_vi}</p>
                </div>
                {w.analysis.cefr && (
                  <span className="shrink-0 rounded bg-amber-50 px-1.5 py-0.5 text-xs font-medium text-amber-700">{w.analysis.cefr}</span>
                )}
              </Link>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
