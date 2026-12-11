"use client";

import Link from "next/link";
import { useSearchParams } from "next/navigation";
import { useEffect, useMemo, useState } from "react";
import { WordsTabs } from "@/components/WordsTabs";
import { api } from "@/lib/client";
import type { Word } from "@/lib/types";

interface Resp {
  words: Word[];
  decks: { id: string; name: string }[];
  deckIdsByWord: Record<string, string[]>;
}

const NO_DECK = "__none";
const CEFR_ORDER = ["A1", "A2", "B1", "B2", "C1", "C2"];

/** AI writes types freely ("Idiom", "phrasal verb"), so group them case-insensitively. */
const typeKey = (t: string) => t.trim().toLowerCase();

export default function WordsPage() {
  const params = useSearchParams();
  const [data, setData] = useState<Resp | null>(null);
  const [error, setError] = useState("");
  const [q, setQ] = useState("");
  const [deck, setDeck] = useState(params.get("deck") ?? "");
  const [type, setType] = useState("");
  const [cefr, setCefr] = useState("");

  useEffect(() => {
    api<Resp>("/api/words")
      .then(setData)
      .catch((e) => setError(e.message));
  }, []);

  const words = data?.words ?? null;
  const deckName = useMemo(() => new Map(data?.decks.map((d) => [d.id, d.name])), [data]);

  const types = useMemo(() => {
    const seen = new Map<string, string>();
    for (const w of words ?? []) if (w.analysis.type) seen.set(typeKey(w.analysis.type), w.analysis.type.trim());
    return [...seen].sort((a, b) => a[0].localeCompare(b[0]));
  }, [words]);
  const levels = useMemo(
    () => CEFR_ORDER.filter((l) => words?.some((w) => w.analysis.cefr?.toUpperCase().startsWith(l))),
    [words],
  );

  const filtered = useMemo(() => {
    if (!words || !data) return [];
    const s = q.trim().toLowerCase();
    return words.filter((w) => {
      const decks = data.deckIdsByWord[w.id] ?? [];
      if (deck === NO_DECK ? decks.length > 0 : deck && !decks.includes(deck)) return false;
      if (type && typeKey(w.analysis.type) !== type) return false;
      if (cefr && !w.analysis.cefr?.toUpperCase().startsWith(cefr)) return false;
      return (
        !s ||
        w.phrase.toLowerCase().includes(s) ||
        w.analysis.headword.toLowerCase().includes(s) ||
        w.analysis.meaning_vi.toLowerCase().includes(s)
      );
    });
  }, [words, data, q, deck, type, cefr]);

  const filtering = Boolean(deck || type || cefr || q.trim());
  const chip = (on: boolean) =>
    `shrink-0 rounded-full px-3 py-1 text-sm font-medium ring-1 ${
      on ? "bg-indigo-600 text-white ring-indigo-600" : "bg-white text-slate-600 ring-slate-200"
    }`;

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <WordsTabs />
        <Link href="/add" className="btn-primary py-1.5 text-sm">
          + Thêm
        </Link>
      </div>
      <input className="input" placeholder="Tìm theo tiếng Anh hoặc tiếng Việt…" value={q} onChange={(e) => setQ(e.target.value)} />

      {data && data.words.length > 0 && (
        <div className="space-y-2">
          <div className="flex items-center gap-2">
            <select
              className="rounded-full border border-slate-300 bg-white px-3 py-1 text-sm font-medium text-slate-700"
              value={deck}
              onChange={(e) => setDeck(e.target.value)}
              aria-label="Lọc theo bộ thẻ"
            >
              <option value="">Tất cả bộ thẻ</option>
              {data.decks.map((d) => (
                <option key={d.id} value={d.id}>
                  {d.name}
                </option>
              ))}
              <option value={NO_DECK}>Chưa vào bộ nào</option>
            </select>
            {filtering && (
              <button
                className="text-sm font-medium text-indigo-600"
                onClick={() => {
                  setDeck("");
                  setType("");
                  setCefr("");
                  setQ("");
                }}
              >
                Bỏ lọc
              </button>
            )}
          </div>
          <div className="-mx-4 flex gap-1.5 overflow-x-auto px-4 pb-1">
            {levels.map((l) => (
              <button key={l} className={chip(cefr === l)} onClick={() => setCefr(cefr === l ? "" : l)}>
                {l}
              </button>
            ))}
            {levels.length > 0 && types.length > 0 && <span className="mx-1 w-px shrink-0 bg-slate-200" />}
            {types.map(([key, label]) => (
              <button key={key} className={chip(type === key)} onClick={() => setType(type === key ? "" : key)}>
                {label}
              </button>
            ))}
          </div>
        </div>
      )}

      {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}
      {!words && !error && <div className="card h-40 animate-pulse" />}
      {words && (
        <p className="text-sm text-slate-500">
          {filtering ? `${filtered.length} / ${words.length} từ` : `${words.length} từ`}
        </p>
      )}
      {words && filtered.length === 0 && (
        <p className="py-8 text-center text-slate-500">{words.length ? "Không có từ nào khớp." : "Chưa có từ nào."}</p>
      )}
      {filtered.length > 0 && (
        <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
          {filtered.map((w) => {
            const decks = (data?.deckIdsByWord[w.id] ?? []).map((id) => deckName.get(id)).filter(Boolean);
            return (
              <li key={w.id}>
                <Link href={`/words/${w.id}`} className="flex items-center gap-3 px-4 py-3 hover:bg-slate-50">
                  <div className="min-w-0 flex-1">
                    <p className="font-medium">{w.analysis.headword || w.phrase}</p>
                    <p className="truncate text-sm text-slate-500">{w.analysis.meaning_vi}</p>
                    {decks.length > 0 && <p className="truncate text-xs text-indigo-600">{decks.join(" · ")}</p>}
                  </div>
                  {w.analysis.cefr && (
                    <span className="shrink-0 rounded bg-amber-50 px-1.5 py-0.5 text-xs font-medium text-amber-700">
                      {w.analysis.cefr}
                    </span>
                  )}
                </Link>
              </li>
            );
          })}
        </ul>
      )}
    </div>
  );
}
