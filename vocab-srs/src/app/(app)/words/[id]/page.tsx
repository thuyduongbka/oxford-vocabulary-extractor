"use client";

import { useParams, useRouter } from "next/navigation";
import { useCallback, useEffect, useState } from "react";
import { AnalysisView } from "@/components/AnalysisView";
import { DeckPicker, type DeckOption } from "@/components/DeckPicker";
import { api } from "@/lib/client";
import type { CardRow, Word } from "@/lib/types";

const KIND = { recognition: "Nhớ nghĩa", cloze: "Điền chỗ trống", production: "Dịch sang Anh" } as const;
const STATE = ["Mới", "Đang học", "Ôn tập", "Học lại"];

function dueText(iso: string) {
  const ms = new Date(iso).getTime() - Date.now();
  if (ms <= 0) return "đến hạn";
  const d = Math.round(ms / 86_400_000);
  if (d >= 1) return `sau ${d} ngày`;
  const h = Math.round(ms / 3_600_000);
  return h >= 1 ? `sau ${h} giờ` : `sau ${Math.max(1, Math.round(ms / 60_000))} phút`;
}

type Resp = { word: Word; cards: CardRow[]; inNotebook: boolean; decks?: DeckOption[]; deckIds?: string[] };

export default function WordDetailPage() {
  const { id } = useParams<{ id: string }>();
  const router = useRouter();
  const [data, setData] = useState<Resp | null>(null);
  const [error, setError] = useState("");
  const [confirm, setConfirm] = useState(false);
  const [busy, setBusy] = useState(false);
  const [shareMsg, setShareMsg] = useState("");

  const load = useCallback(() => api<Resp>(`/api/words/${id}`).then(setData), [id]);
  useEffect(() => {
    load().catch((e) => setError(e.message));
  }, [load]);

  async function addToMine() {
    setBusy(true);
    try {
      await api("/api/words", { body: { sharedId: id } });
      await load();
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  async function setDecks(deckIds: string[], newDecks: string[]) {
    // optimistic for ticks; new names need the server to create them
    setData((d) => (d ? { ...d, deckIds } : d));
    try {
      const r = await api<{ deckIds: string[]; decks: DeckOption[] }>(`/api/words/${id}`, {
        method: "PATCH",
        body: { deckIds, newDecks },
      });
      setData((d) => (d ? { ...d, deckIds: r.deckIds, decks: r.decks } : d));
    } catch (e) {
      setError((e as Error).message);
    }
  }

  async function share(phrase: string) {
    const url = `${location.origin}/words/${id}`;
    try {
      if (navigator.share) {
        await navigator.share({ title: phrase, text: `“${phrase}” trong Sổ từ vựng`, url });
        return;
      }
      await navigator.clipboard.writeText(url);
      setShareMsg("Đã copy link");
    } catch (e) {
      if ((e as Error).name !== "AbortError") setShareMsg(url);
    }
  }

  async function remove() {
    try {
      await api(`/api/words/${id}`, { method: "DELETE" });
      router.replace("/words");
    } catch (e) {
      setError((e as Error).message);
    }
  }

  if (error) return <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>;
  if (!data) return <div className="card h-64 animate-pulse" />;

  const { word, cards, inNotebook } = data;
  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <button onClick={() => router.back()} className="text-sm font-medium text-indigo-600">
          ← Quay lại
        </button>
        <div className="flex items-center gap-2">
          {shareMsg && <span className="max-w-48 truncate text-xs text-slate-500">{shareMsg}</span>}
          <button onClick={() => share(word.analysis.headword)} className="btn-ghost py-1.5 text-sm">
            ↗ Chia sẻ
          </button>
        </div>
      </div>
      {!inNotebook && (
        <div className="flex items-center justify-between gap-3 rounded-xl bg-indigo-50 px-4 py-3">
          <p className="text-sm text-indigo-900">Từ được chia sẻ, chưa có trong sổ của bạn.</p>
          <button className="btn-primary shrink-0 py-1.5 text-sm" onClick={addToMine} disabled={busy}>
            {busy ? "…" : "+ Thêm vào sổ"}
          </button>
        </div>
      )}
      {inNotebook && word.phrase.toLowerCase() !== word.analysis.headword.toLowerCase() && (
        <p className="text-sm text-slate-500">Bạn đã nhập: “{word.phrase}”</p>
      )}
      <article className="card">
        <AnalysisView a={word.analysis} context={word.context} sourceUrl={word.source_url} />
      </article>

      {inNotebook && (
        <section className="card space-y-2">
          <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-500">Bộ thẻ</h3>
          <DeckPicker decks={data.decks ?? []} selected={data.deckIds ?? []} newNames={[]} onChange={setDecks} />
        </section>
      )}

      {inNotebook && (
        <section className="card space-y-2">
          <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-500">Lịch ôn</h3>
          <ul className="space-y-1 text-sm">
            {cards.map((c) => (
              <li key={c.id} className="flex justify-between">
                <span>{KIND[c.kind]}</span>
                <span className="text-slate-500">
                  {STATE[c.state]} · {dueText(c.due)}
                  {c.fsrs.reps > 0 && ` · đã ôn ${c.fsrs.reps} lần`}
                </span>
              </li>
            ))}
          </ul>
        </section>
      )}

      {inNotebook && (
        <div className="flex justify-end">
          {confirm ? (
            <div className="flex items-center gap-2">
              <span className="text-sm text-slate-600">Xoá hẳn cụm này?</span>
              <button className="btn-ghost py-1.5 text-sm" onClick={() => setConfirm(false)}>
                Huỷ
              </button>
              <button className="btn bg-red-600 py-1.5 text-sm text-white hover:bg-red-700" onClick={remove}>
                Xoá
              </button>
            </div>
          ) : (
            <button className="text-sm font-medium text-red-600" onClick={() => setConfirm(true)}>
              Xoá khỏi sổ
            </button>
          )}
        </div>
      )}
    </div>
  );
}
