"use client";

import Link from "next/link";
import { useParams, useRouter } from "next/navigation";
import { useCallback, useEffect, useMemo, useState } from "react";
import { api } from "@/lib/client";
import type { Word } from "@/lib/types";

type DeckRef = { id: string; name: string };

type Resp = {
  deck: DeckRef;
  parent: DeckRef | null;
  /** sub-decks; count includes their own sub-decks */
  children: (DeckRef & { count: number; subDecks: number })[];
  /** words of this deck and every sub-deck */
  totalWords: number;
  owner: boolean;
  /** owner: the deck's own words; shared view: every word of the tree */
  words: Word[];
  /** owner: decks this one may move into */
  moveTargets?: DeckRef[];
  /** owner: existing decks that may be put inside this one */
  childCandidates?: DeckRef[];
  /** shared view: which of the deck's words I already have */
  inNotebook?: string[];
};

const WORDS_PAGE = 50;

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
  const [subName, setSubName] = useState("");
  const [page, setPage] = useState(0);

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

  const setParent = (deckId: string, parentId: string | null) =>
    run(async () => {
      await api(`/api/decks/${deckId}`, { method: "PATCH", body: { parentId } });
      await load();
    });

  const createSub = () =>
    run(async () => {
      await api("/api/decks", { body: { name: subName, parentId: id } });
      setSubName("");
      await load();
    });

  const remove = () =>
    run(async () => {
      await api(`/api/decks/${id}`, { method: "DELETE" });
      router.replace(parent ? `/decks/${parent.id}` : "/decks");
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

  const { deck, owner, words, parent, children } = data;
  const have = new Set(data.inNotebook ?? []);
  const missing = words.filter((w) => !have.has(w.id)).length;
  const pages = Math.max(1, Math.ceil(words.length / WORDS_PAGE));
  const current = Math.min(page, pages - 1);
  const pageWords = words.slice(current * WORDS_PAGE, (current + 1) * WORDS_PAGE);

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <Link
          href={parent ? `/decks/${parent.id}` : owner ? "/decks" : "/"}
          className="min-w-0 truncate text-sm font-medium text-indigo-600"
        >
          ← {parent ? parent.name : owner ? "Bộ thẻ" : "Trang chủ"}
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
              <p className="text-sm text-slate-500">
                {data.totalWords} từ
                {children.length > 0 && ` · ${children.length} bộ con`}
              </p>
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

      {(children.length > 0 || owner) && (
        <SubDecks
          subDecks={children}
          owner={owner}
          busy={busy}
          candidates={data.childCandidates ?? []}
          subName={subName}
          setSubName={setSubName}
          onCreate={createSub}
          onAdd={(childId) => setParent(childId, id)}
          onTakeOut={(childId) => setParent(childId, null)}
        />
      )}

      {owner && children.length > 0 && words.length > 0 && (
        <h2 className="pt-1 text-sm font-semibold text-slate-500">Từ riêng của bộ này ({words.length})</h2>
      )}

      {words.length === 0 ? (
        children.length > 0 ? null : (
        <p className="py-6 text-center text-slate-500">
          Bộ này chưa có từ nào.{" "}
          {owner && (
            <Link href={`/add?deck=${deck.id}`} className="font-medium text-indigo-600">
              + Thêm từ vào bộ
            </Link>
          )}
        </p>
        )
      ) : (
        <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
          {pageWords.map((w) => (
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

      {owner && (
        <MoveDeck
          current={parent}
          targets={data.moveTargets ?? []}
          busy={busy}
          onMove={(parentId) => setParent(id, parentId)}
        />
      )}

      {owner && (
        <div className="flex justify-end">
          {confirmDelete ? (
            <div className="flex items-center gap-2">
              <span className="text-sm text-slate-600">
                Xoá bộ thẻ? (các từ vẫn còn trong sổ{children.length > 0 ? ", bộ con ra ngoài cùng" : ""})
              </span>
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

function SubDecks({
  subDecks,
  owner,
  busy,
  candidates,
  subName,
  setSubName,
  onCreate,
  onAdd,
  onTakeOut,
}: {
  subDecks: (DeckRef & { count: number; subDecks: number })[];
  owner: boolean;
  busy: boolean;
  candidates: DeckRef[];
  subName: string;
  setSubName: (s: string) => void;
  onCreate: () => void;
  onAdd: (deckId: string) => void;
  onTakeOut: (deckId: string) => void;
}) {
  const [adding, setAdding] = useState(false);
  const sorted = useMemo(() => [...candidates].sort((a, b) => a.name.localeCompare(b.name)), [candidates]);
  return (
    <section className="space-y-2">
      <div className="flex items-center justify-between">
        <h2 className="text-sm font-semibold text-slate-500">Bộ con{subDecks.length > 0 && ` (${subDecks.length})`}</h2>
        {owner && !adding && (
          <button className="text-sm font-medium text-indigo-600" onClick={() => setAdding(true)}>
            + Thêm bộ con
          </button>
        )}
      </div>
      {subDecks.length > 0 && (
        <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
          {subDecks.map((c) => (
            <li key={c.id} className="flex items-center gap-2 pr-2">
              <Link href={`/decks/${c.id}`} className="flex min-w-0 flex-1 items-center gap-3 px-4 py-2.5 hover:bg-slate-50">
                <span className="shrink-0 text-slate-400" aria-hidden>
                  {c.subDecks > 0 ? "🗂️" : "📄"}
                </span>
                <span className="min-w-0 flex-1 truncate font-medium">{c.name}</span>
                <span className="shrink-0 text-xs tabular-nums text-slate-500">
                  {c.count} từ{c.subDecks > 0 && ` · ${c.subDecks} bộ con`}
                </span>
              </Link>
              {owner && (
                <button
                  className="rounded-lg px-2 py-1 text-slate-400 hover:bg-slate-100 hover:text-red-600"
                  onClick={() => onTakeOut(c.id)}
                  disabled={busy}
                  aria-label={`Đưa ${c.name} ra khỏi bộ này`}
                  title="Đưa ra khỏi bộ này (bộ con vẫn còn, ra ngoài cùng)"
                >
                  ✕
                </button>
              )}
            </li>
          ))}
        </ul>
      )}
      {owner && subDecks.length === 0 && !adding && (
        <p className="text-sm text-slate-400">Chưa có bộ con. Gom các bộ nhỏ (vd: từng bài nghe) vào đây.</p>
      )}
      {owner && adding && (
        <div className="card space-y-3 p-4">
          {sorted.length > 0 && (
            <label className="block space-y-1">
              <span className="text-sm text-slate-600">Đưa bộ có sẵn vào đây</span>
              <select
                className="select w-full"
                value=""
                disabled={busy}
                onChange={(e) => e.target.value && onAdd(e.target.value)}
              >
                <option value="">Chọn bộ thẻ…</option>
                {sorted.map((d) => (
                  <option key={d.id} value={d.id}>
                    {d.name}
                  </option>
                ))}
              </select>
            </label>
          )}
          <form
            className="flex gap-2"
            onSubmit={(e) => {
              e.preventDefault();
              if (subName.trim()) onCreate();
            }}
          >
            <input
              className="input"
              placeholder="Hoặc tạo bộ con mới…"
              value={subName}
              maxLength={40}
              onChange={(e) => setSubName(e.target.value)}
            />
            <button className="btn-primary shrink-0" disabled={busy || !subName.trim()}>
              Tạo
            </button>
          </form>
          <button className="text-sm text-slate-500" onClick={() => setAdding(false)}>
            Xong
          </button>
        </div>
      )}
    </section>
  );
}

/** Put this deck inside another one, or back at the top level. */
function MoveDeck({
  current,
  targets,
  busy,
  onMove,
}: {
  current: DeckRef | null;
  targets: DeckRef[];
  busy: boolean;
  onMove: (parentId: string | null) => void;
}) {
  const sorted = useMemo(() => [...targets].sort((a, b) => a.name.localeCompare(b.name)), [targets]);
  if (sorted.length === 0 && !current) return null;
  return (
    <label className="flex items-center justify-between gap-3 text-sm">
      <span className="shrink-0 text-slate-500">Nằm trong bộ</span>
      <select
        className="select min-w-0 max-w-64"
        value={current?.id ?? ""}
        disabled={busy}
        onChange={(e) => onMove(e.target.value || null)}
      >
        <option value="">(không, ở ngoài cùng)</option>
        {sorted.map((d) => (
          <option key={d.id} value={d.id}>
            {d.name}
          </option>
        ))}
      </select>
    </label>
  );
}
