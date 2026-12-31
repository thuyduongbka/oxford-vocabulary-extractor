"use client";

import Link from "next/link";
import { useCallback, useEffect, useMemo, useState } from "react";
import { WordsTabs } from "@/components/WordsTabs";
import { api } from "@/lib/client";

interface DeckSummary {
  id: string;
  name: string;
  parent_id: string | null;
  subDecks: number;
  /** words of the deck and its sub-decks */
  count: number;
  due: number;
}

const PAGE = 20;

export default function DecksPage() {
  const [decks, setDecks] = useState<DeckSummary[] | null>(null);
  const [error, setError] = useState("");
  const [name, setName] = useState("");
  const [busy, setBusy] = useState(false);
  const [q, setQ] = useState("");
  const [page, setPage] = useState(0);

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

  // top-level decks only; a search looks through every deck, sub-decks too
  const shown = useMemo(() => {
    if (!decks) return [];
    const term = q.trim().toLowerCase();
    const list = term ? decks.filter((d) => d.name.toLowerCase().includes(term)) : decks.filter((d) => !d.parent_id);
    // decks that hold other decks first, then by name (the server sorts by name)
    return [...list].sort((a, b) => Number(b.subDecks > 0) - Number(a.subDecks > 0));
  }, [decks, q]);
  const pages = Math.max(1, Math.ceil(shown.length / PAGE));
  const current = Math.min(page, pages - 1);
  const rows = shown.slice(current * PAGE, (current + 1) * PAGE);
  const nameOf = useMemo(() => new Map(decks?.map((d) => [d.id, d.name])), [decks]);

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
          <p className="text-sm">Tạo bộ ở trên, hoặc chọn bộ khi lưu từ. Một từ có thể nằm trong nhiều bộ.</p>
        </div>
      )}
      {decks && decks.length > 0 && (
        <>
          {decks.length > PAGE && (
            <input
              className="input"
              placeholder="Tìm bộ thẻ…"
              value={q}
              onChange={(e) => {
                setQ(e.target.value);
                setPage(0);
              }}
            />
          )}
          {rows.length === 0 ? (
            <p className="py-4 text-center text-sm text-slate-500">Không có bộ nào khớp.</p>
          ) : (
            <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
              {rows.map((d) => (
                <li key={d.id} className="flex items-center gap-2 pr-2">
                  <Link href={`/decks/${d.id}`} className="flex min-w-0 flex-1 items-center gap-3 px-4 py-2.5 hover:bg-slate-50">
                    <span className="shrink-0 text-slate-400" aria-hidden>
                      {d.subDecks > 0 ? "🗂️" : "📄"}
                    </span>
                    <div className="min-w-0 flex-1">
                      <p className="truncate font-medium">{d.name}</p>
                      <p className="truncate text-xs text-slate-500">
                        {q.trim() && d.parent_id && nameOf.get(d.parent_id) && <>trong {nameOf.get(d.parent_id)} · </>}
                        {d.count} từ{d.subDecks > 0 && ` · ${d.subDecks} bộ con`}
                      </p>
                    </div>
                  </Link>
                  {d.due > 0 ? (
                    <Link
                      href={`/review?deck=${d.id}`}
                      className="shrink-0 rounded-full bg-indigo-600 px-3 py-1 text-xs font-semibold text-white hover:bg-indigo-700"
                      title="Ôn bộ này"
                    >
                      Ôn {d.due}
                    </Link>
                  ) : (
                    <span className="shrink-0 px-3 text-xs text-slate-400">xong</span>
                  )}
                </li>
              ))}
            </ul>
          )}
          {pages > 1 && (
            <nav className="flex items-center justify-center gap-3 text-sm" aria-label="Trang">
              <button className="btn-ghost px-3 py-1" disabled={current === 0} onClick={() => setPage(current - 1)}>
                ‹ Trước
              </button>
              <span className="tabular-nums text-slate-500">
                {current + 1}/{pages}
              </span>
              <button className="btn-ghost px-3 py-1" disabled={current >= pages - 1} onClick={() => setPage(current + 1)}>
                Sau ›
              </button>
            </nav>
          )}
        </>
      )}
    </div>
  );
}
