"use client";

import Link from "next/link";
import { useParams, useRouter } from "next/navigation";
import { useCallback, useEffect, useState } from "react";
import { api } from "@/lib/client";
import type { Word } from "@/lib/types";

type Resp = {
  deck: { id: string; name: string };
  owner: boolean;
  words: Word[];
  /** shared view: which of the deck's words I already have */
  inNotebook?: string[];
};

export default function DeckPage() {
  const { id } = useParams<{ id: string }>();
  const router = useRouter();
  const [data, setData] = useState<Resp | null>(null);
  const [error, setError] = useState("");
  const [msg, setMsg] = useState("");
  const [busy, setBusy] = useState(false);
  const [renaming, setRenaming] = useState(false);
  const [name, setName] = useState("");
  const [confirmDelete, setConfirmDelete] = useState(false);

  const load = useCallback(() => api<Resp>(`/api/decks/${id}`).then(setData), [id]);
  useEffect(() => {
    load().catch((e) => setError(e.message));
  }, [load]);

  async function run(fn: () => Promise<unknown>) {
    setBusy(true);
    setError("");
    try {
      await fn();
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  const rename = () =>
    run(async () => {
      await api(`/api/decks/${id}`, { method: "PATCH", body: { name } });
      setRenaming(false);
      await load();
    });

  const removeWord = (wordId: string) =>
    run(async () => {
      await api(`/api/decks/${id}`, { method: "PATCH", body: { removeWordIds: [wordId] } });
      await load();
    });

  const remove = () =>
    run(async () => {
      await api(`/api/decks/${id}`, { method: "DELETE" });
      router.replace("/decks");
    });

  const copy = () =>
    run(async () => {
      const r = await api<{ deckId: string; added: number; total: number }>(`/api/decks/${id}/copy`, { method: "POST" });
      router.replace(`/decks/${r.deckId}`);
    });

  async function share() {
    const url = `${location.origin}/decks/${id}`;
    try {
      if (navigator.share) {
        await navigator.share({ title: data?.deck.name, text: `Bộ thẻ “${data?.deck.name}” trong Sổ từ vựng`, url });
        return;
      }
      await navigator.clipboard.writeText(url);
      setMsg("Đã copy link");
    } catch (e) {
      if ((e as Error).name !== "AbortError") setMsg(url);
    }
  }

  if (error && !data) return <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>;
  if (!data) return <div className="card h-64 animate-pulse" />;

  const { deck, owner, words } = data;
  const have = new Set(data.inNotebook ?? []);
  const missing = words.filter((w) => !have.has(w.id)).length;

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <Link href={owner ? "/decks" : "/"} className="text-sm font-medium text-indigo-600">
          ← {owner ? "Bộ thẻ" : "Trang chủ"}
        </Link>
        <div className="flex items-center gap-2">
          {msg && <span className="max-w-48 truncate text-xs text-slate-500">{msg}</span>}
          <button onClick={share} className="btn-ghost py-1.5 text-sm">
            ↗ Chia sẻ
          </button>
        </div>
      </div>

      <section className="card space-y-3">
        {renaming ? (
          <form
            className="flex gap-2"
            onSubmit={(e) => {
              e.preventDefault();
              rename();
            }}
          >
            <input className="input" value={name} maxLength={40} autoFocus onChange={(e) => setName(e.target.value)} />
            <button className="btn-primary shrink-0" disabled={busy || !name.trim()}>
              Lưu
            </button>
            <button type="button" className="btn-ghost shrink-0" onClick={() => setRenaming(false)}>
              Huỷ
            </button>
          </form>
        ) : (
          <div className="flex items-start justify-between gap-2">
            <div>
              <h1 className="text-2xl font-bold">{deck.name}</h1>
              <p className="text-sm text-slate-500">{words.length} từ</p>
            </div>
            {owner && (
              <button
                className="text-sm font-medium text-slate-500 hover:text-slate-700"
                onClick={() => {
                  setName(deck.name);
                  setRenaming(true);
                }}
              >
                Đổi tên
              </button>
            )}
          </div>
        )}

        {owner ? (
          <div className="flex flex-wrap gap-2">
            <Link href={`/review?deck=${deck.id}`} className="btn-primary w-full whitespace-nowrap sm:w-auto sm:flex-1">
              Ôn bộ này
            </Link>
            <Link href={`/add?deck=${deck.id}`} className="btn-ghost flex-1 whitespace-nowrap sm:flex-none">
              + Thêm từ
            </Link>
            <Link href={`/words?deck=${deck.id}`} className="btn-ghost flex-1 whitespace-nowrap sm:flex-none">
              Lọc trong sổ
            </Link>
          </div>
        ) : (
          <div className="space-y-2 rounded-xl bg-indigo-50 px-4 py-3">
            <p className="text-sm text-indigo-900">
              Bộ thẻ được chia sẻ.{" "}
              {missing === 0 ? "Bạn đã có đủ các từ này." : `${missing} từ chưa có trong sổ của bạn.`}
            </p>
            <button className="btn-primary w-full" onClick={copy} disabled={busy}>
              {busy ? "…" : "+ Thêm cả bộ vào sổ của tôi"}
            </button>
          </div>
        )}
      </section>

      {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}

      {words.length === 0 ? (
        <p className="py-6 text-center text-slate-500">
          Bộ này chưa có từ nào.{" "}
          {owner && (
            <Link href={`/add?deck=${deck.id}`} className="font-medium text-indigo-600">
              + Thêm từ vào bộ
            </Link>
          )}
        </p>
      ) : (
        <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
          {words.map((w) => (
            <li key={w.id} className="flex items-center gap-2 pr-2">
              <Link href={`/words/${w.id}`} className="flex min-w-0 flex-1 items-center gap-3 px-4 py-3 hover:bg-slate-50">
                <div className="min-w-0 flex-1">
                  <p className="font-medium">
                    {w.analysis.headword || w.phrase}
                    {!owner && have.has(w.id) && <span className="ml-2 text-xs font-normal text-emerald-600">✓ đã có</span>}
                  </p>
                  <p className="truncate text-sm text-slate-500">{w.analysis.meaning_vi}</p>
                </div>
                {w.analysis.cefr && (
                  <span className="shrink-0 rounded bg-amber-50 px-1.5 py-0.5 text-xs font-medium text-amber-700">
                    {w.analysis.cefr}
                  </span>
                )}
              </Link>
              {owner && (
                <button
                  className="rounded-lg px-2 py-1 text-slate-400 hover:bg-slate-100 hover:text-red-600"
                  onClick={() => removeWord(w.id)}
                  disabled={busy}
                  aria-label={`Bỏ ${w.analysis.headword} khỏi bộ`}
                  title="Bỏ khỏi bộ (từ vẫn còn trong sổ)"
                >
                  ✕
                </button>
              )}
            </li>
          ))}
        </ul>
      )}

      {owner && (
        <div className="flex justify-end">
          {confirmDelete ? (
            <div className="flex items-center gap-2">
              <span className="text-sm text-slate-600">Xoá bộ thẻ? (các từ vẫn còn trong sổ)</span>
              <button className="btn-ghost py-1.5 text-sm" onClick={() => setConfirmDelete(false)}>
                Huỷ
              </button>
              <button className="btn bg-red-600 py-1.5 text-sm text-white hover:bg-red-700" onClick={remove} disabled={busy}>
                Xoá
              </button>
            </div>
          ) : (
            <button className="text-sm font-medium text-red-600" onClick={() => setConfirmDelete(true)}>
              Xoá bộ thẻ
            </button>
          )}
        </div>
      )}
    </div>
  );
}
