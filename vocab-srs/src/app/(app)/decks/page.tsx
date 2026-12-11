"use client";

import Link from "next/link";
import { useCallback, useEffect, useState } from "react";
import { WordsTabs } from "@/components/WordsTabs";
import { api } from "@/lib/client";

interface DeckSummary {
  id: string;
  name: string;
  count: number;
  due: number;
}

export default function DecksPage() {
  const [decks, setDecks] = useState<DeckSummary[] | null>(null);
  const [error, setError] = useState("");
  const [name, setName] = useState("");
  const [busy, setBusy] = useState(false);

  const load = useCallback(
    () =>
      api<{ decks: DeckSummary[] }>("/api/decks")
        .then((r) => setDecks(r.decks))
        .catch((e) => setError(e.message)),
    [],
  );
  useEffect(() => {
    load();
  }, [load]);

  async function create(e: React.FormEvent) {
    e.preventDefault();
    if (!name.trim()) return;
    setBusy(true);
    setError("");
    try {
      await api("/api/decks", { body: { name } });
      setName("");
      await load();
    } catch (err) {
      setError((err as Error).message);
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="space-y-4">
      <WordsTabs />
      <form onSubmit={create} className="flex gap-2">
        <input
          className="input"
          placeholder="Tên bộ thẻ mới, vd: Phim Friends, Công việc…"
          value={name}
          maxLength={40}
          onChange={(e) => setName(e.target.value)}
        />
        <button className="btn-primary shrink-0" disabled={busy || !name.trim()}>
          Tạo
        </button>
      </form>
      {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}
      {!decks && !error && <div className="card h-40 animate-pulse" />}
      {decks?.length === 0 && (
        <div className="card space-y-1 text-center text-slate-500">
          <p className="text-3xl">🗂️</p>
          <p>Chưa có bộ thẻ nào.</p>
          <p className="text-sm">
            Tạo bộ ở trên, hoặc chọn bộ khi lưu từ: AI sẽ gợi ý bộ phù hợp. Một từ có thể nằm trong nhiều bộ.
          </p>
        </div>
      )}
      {decks && decks.length > 0 && (
        <ul className="grid gap-3 sm:grid-cols-2">
          {decks.map((d) => (
            <li key={d.id} className="card flex flex-col gap-3 p-4">
              <Link href={`/decks/${d.id}`} className="min-w-0">
                <p className="truncate text-lg font-semibold">{d.name}</p>
                <p className="text-sm text-slate-500">
                  {d.count} từ
                  {d.due > 0 && <span className="font-medium text-indigo-600"> · {d.due} thẻ đến hạn</span>}
                </p>
              </Link>
              <div className="mt-auto flex gap-2">
                <Link
                  href={`/review?deck=${d.id}`}
                  className={`btn-primary flex-1 py-1.5 text-sm ${d.due === 0 ? "pointer-events-none opacity-50" : ""}`}
                >
                  Ôn bộ này
                </Link>
                <Link href={`/decks/${d.id}`} className="btn-ghost py-1.5 text-sm">
                  Xem
                </Link>
              </div>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
