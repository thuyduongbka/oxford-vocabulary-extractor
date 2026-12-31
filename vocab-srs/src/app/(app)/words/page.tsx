"use client";

import Link from "next/link";
import { useSearchParams } from "next/navigation";
import { useCallback, useEffect, useMemo, useState } from "react";
import { DeckPicker } from "@/components/DeckPicker";
import { WordsTabs } from "@/components/WordsTabs";
import { api } from "@/lib/client";
import { MASTERY, type Mastery } from "@/lib/mastery";
import type { Word } from "@/lib/types";
import { typeLabel } from "@/lib/wordType";

interface Resp {
  words: Word[];
  decks: { id: string; name: string; parent_id?: string | null }[];
  deckIdsByWord: Record<string, string[]>;
  masteryByWord: Record<string, Mastery>;
}

const MASTERY_OF = new Map(MASTERY.map((m) => [m.id, m]));

/** How well the word is known: a dot in the level's color, and its name from the sm breakpoint on. */
function MasteryBadge({ level }: { level: Mastery }) {
  const m = MASTERY_OF.get(level)!;
  return (
    <span className="flex shrink-0 items-center gap-1.5 text-xs text-slate-500" title={`${m.label}: ${m.hint}`}>
      <span className="h-2.5 w-2.5 rounded-full ring-1 ring-indigo-200" style={{ background: m.color }} aria-hidden />
      <span className="hidden w-16 sm:inline">{m.label}</span>
      <span className="sr-only sm:hidden">{m.label}</span>
    </span>
  );
}

const NO_DECK = "__none";
const CEFR_ORDER = ["A1", "A2", "B1", "B2", "C1", "C2"];
const PAGE_SIZE = 50;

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
  const [level, setLevel] = useState<Mastery | "">("");
  const [page, setPage] = useState(1);
  /** multi-select: words chosen across pages */
  const [selecting, setSelecting] = useState(false);
  const [selected, setSelected] = useState<Set<string>>(new Set());
  const [picking, setPicking] = useState(false);
  const [deckIds, setDeckIds] = useState<string[]>([]);
  const [newDecks, setNewDecks] = useState<string[]>([]);
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState("");

  const load = useCallback(
    () =>
      api<Resp>("/api/words")
        .then(setData)
        .catch((e) => setError(e.message)),
    [],
  );
  useEffect(() => {
    load();
  }, [load]);

  const words = data?.words ?? null;
  const deckName = useMemo(() => new Map(data?.decks.map((d) => [d.id, d.name])), [data]);

  const types = useMemo(() => {
    const seen = new Map<string, string>();
    for (const w of words ?? []) if (w.analysis.type) seen.set(typeKey(w.analysis.type), typeLabel(w.analysis.type));
    return [...seen].sort((a, b) => a[1].localeCompare(b[1], "vi"));
  }, [words]);
  const levels = useMemo(
    () => CEFR_ORDER.filter((l) => words?.some((w) => w.analysis.cefr?.toUpperCase().startsWith(l))),
    [words],
  );

  // the chosen deck and every deck inside it, at any depth
  const deckTree = useMemo(() => {
    if (!deck || deck === NO_DECK || !data) return null;
    const ids = new Set([deck]);
    for (let grew = true; grew; ) {
      grew = false;
      for (const d of data.decks) {
        if (d.parent_id && ids.has(d.parent_id) && !ids.has(d.id)) {
          ids.add(d.id);
          grew = true;
        }
      }
    }
    return ids;
  }, [deck, data]);

  const filtered = useMemo(() => {
    if (!words || !data) return [];
    const s = q.trim().toLowerCase();
    return words.filter((w) => {
      const decks = data.deckIdsByWord[w.id] ?? [];
      if (deck === NO_DECK ? decks.length > 0 : deckTree && !decks.some((d) => deckTree.has(d))) return false;
      if (type && typeKey(w.analysis.type) !== type) return false;
      if (cefr && !w.analysis.cefr?.toUpperCase().startsWith(cefr)) return false;
      if (level && (data.masteryByWord[w.id] ?? "new") !== level) return false;
      return (
        !s ||
        w.phrase.toLowerCase().includes(s) ||
        w.analysis.headword.toLowerCase().includes(s) ||
        w.analysis.meaning_vi.toLowerCase().includes(s)
      );
    });
  }, [words, data, q, deck, deckTree, type, cefr, level]);

  const filtering = Boolean(deck || type || cefr || level || q.trim());
  const pages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const current = Math.min(page, pages);
  const shown = filtered.slice((current - 1) * PAGE_SIZE, current * PAGE_SIZE);
  const allShownSelected = shown.length > 0 && shown.every((w) => selected.has(w.id));
  const allFilteredSelected = filtered.length > 0 && filtered.every((w) => selected.has(w.id));

  function goTo(p: number) {
    setPage(p);
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function toggle(id: string) {
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  }

  function selectMany(ids: string[], on: boolean) {
    setSelected((prev) => {
      const next = new Set(prev);
      for (const id of ids) {
        if (on) next.add(id);
        else next.delete(id);
      }
      return next;
    });
  }

  function stopSelecting() {
    setSelecting(false);
    setSelected(new Set());
    setPicking(false);
    setDeckIds([]);
    setNewDecks([]);
  }

  async function addToDecks() {
    setBusy(true);
    setError("");
    try {
      const r = await api<{ added: number; decks: { name: string }[] }>("/api/decks/add-words", {
        body: { wordIds: [...selected], deckIds, newDecks },
      });
      setMsg(`✓ Đã thêm ${r.added} từ vào ${r.decks.map((d) => `“${d.name}”`).join(", ")}`);
      stopSelecting();
      await load();
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <WordsTabs />
        <Link href="/add" className="btn-primary py-1.5 text-sm">
          + Thêm
        </Link>
      </div>
      <input
        className="input"
        placeholder="Tìm theo tiếng Anh hoặc tiếng Việt…"
        value={q}
        onChange={(e) => {
          setQ(e.target.value);
          setPage(1);
        }}
      />

      {data && data.words.length > 0 && (
        <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
          <select
            className={`select min-w-0 ${deck ? "select-on" : ""}`}
            value={deck}
            onChange={(e) => {
              setDeck(e.target.value);
              setPage(1);
            }}
            aria-label="Lọc theo bộ thẻ"
          >
            <option value="">Bộ thẻ</option>
            {data.decks.map((d) => (
              <option key={d.id} value={d.id}>
                {d.name}
              </option>
            ))}
            <option value={NO_DECK}>Chưa vào bộ nào</option>
          </select>
          <select
            className={`select min-w-0 ${level ? "select-on" : ""}`}
            value={level}
            onChange={(e) => {
              setLevel(e.target.value as Mastery | "");
              setPage(1);
            }}
            aria-label="Lọc theo mức độ thuộc"
          >
            <option value="">Mức độ thuộc</option>
            {MASTERY.map((m) => (
              <option key={m.id} value={m.id}>
                {m.label}
              </option>
            ))}
          </select>
          {levels.length > 0 && (
            <select
              className={`select min-w-0 ${cefr ? "select-on" : ""}`}
              value={cefr}
              onChange={(e) => {
                setCefr(e.target.value);
                setPage(1);
              }}
              aria-label="Lọc theo cấp độ"
            >
              <option value="">Cấp độ</option>
              {levels.map((l) => (
                <option key={l} value={l}>
                  {l}
                </option>
              ))}
            </select>
          )}
          {types.length > 0 && (
            <select
              className={`select min-w-0 ${type ? "select-on" : ""}`}
              value={type}
              onChange={(e) => {
                setType(e.target.value);
                setPage(1);
              }}
              aria-label="Lọc theo loại từ"
            >
              <option value="">Loại từ</option>
              {types.map(([key, label]) => (
                <option key={key} value={key}>
                  {label}
                </option>
              ))}
            </select>
          )}
        </div>
      )}

      {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}
      {!words && !error && <div className="card h-40 animate-pulse" />}
      {msg && (
        <p className="flex items-center justify-between gap-2 rounded-xl bg-emerald-50 px-4 py-2 text-sm text-emerald-800">
          <span>{msg}</span>
          <button className="text-emerald-600" onClick={() => setMsg("")} aria-label="Đóng">
            ✕
          </button>
        </p>
      )}
      {words && (
        <div className="flex items-center justify-between gap-2">
          <p className="text-sm text-slate-500">
            {filtering ? `${filtered.length} / ${words.length} từ` : `${words.length} từ`}
            {filtering && (
              <button
                className="ml-3 font-medium text-indigo-600"
                onClick={() => {
                  setDeck("");
                  setType("");
                  setCefr("");
                  setLevel("");
                  setQ("");
                  setPage(1);
                }}
              >
                Bỏ lọc
              </button>
            )}
          </p>
          {words.length > 0 &&
            (selecting ? (
              <button className="text-sm font-medium text-slate-500" onClick={stopSelecting}>
                Huỷ chọn
              </button>
            ) : (
              <button
                className="text-sm font-medium text-indigo-600"
                onClick={() => {
                  setSelecting(true);
                  setMsg("");
                }}
              >
                ☑ Chọn
              </button>
            ))}
        </div>
      )}
      {selecting && filtered.length > 0 && (
        <div className="flex flex-wrap gap-x-4 gap-y-1 text-sm">
          <button
            className="font-medium text-indigo-600"
            onClick={() =>
              selectMany(
                shown.map((w) => w.id),
                !allShownSelected,
              )
            }
          >
            {allShownSelected ? "Bỏ chọn trang này" : "Chọn cả trang"}
          </button>
          {pages > 1 && (
            <button
              className="font-medium text-indigo-600"
              onClick={() =>
                selectMany(
                  filtered.map((w) => w.id),
                  !allFilteredSelected,
                )
              }
            >
              {allFilteredSelected ? `Bỏ chọn cả ${filtered.length} từ` : `Chọn cả ${filtered.length} từ`}
            </button>
          )}
        </div>
      )}
      {words && filtered.length === 0 && (
        <p className="py-8 text-center text-slate-500">{words.length ? "Không có từ nào khớp." : "Chưa có từ nào."}</p>
      )}
      {filtered.length > 0 && (
        // a phone shows only the colored dot, so say what the colors mean
        <p className="flex flex-wrap gap-x-3 gap-y-1 text-xs text-slate-500 sm:hidden">
          {MASTERY.map((m) => (
            <span key={m.id} className="flex items-center gap-1">
              <span className="h-2 w-2 rounded-full ring-1 ring-indigo-200" style={{ background: m.color }} aria-hidden />
              {m.label}
            </span>
          ))}
        </p>
      )}
      {filtered.length > 0 && (
        <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
          {shown.map((w) => {
            const decks = (data?.deckIdsByWord[w.id] ?? [])
              .map((id) => ({ id, name: deckName.get(id) }))
              .filter((d): d is { id: string; name: string } => Boolean(d.name));
            const on = selected.has(w.id);
            // the word's decks: links to the deck (plain text while selecting, the row is one button then)
            const deckLinks = decks.map((d) =>
              selecting ? (
                <span key={d.id} className="px-1.5 py-0.5 text-slate-500">
                  {d.name}
                </span>
              ) : (
                <Link
                  key={d.id}
                  href={`/decks/${d.id}`}
                  className="rounded bg-indigo-50 px-1.5 py-0.5 text-indigo-700 hover:bg-indigo-100"
                >
                  {d.name}
                </Link>
              ),
            );
            const headword = w.analysis.headword || w.phrase;
            const meaning = w.analysis.meaning_vi;
            // the phrase and its whole meaning, wrapping onto more lines when long (never cut)
            const word = (
              <span className="block break-words">
                <span className="font-medium text-slate-900">{headword}</span>
                <span className="text-sm text-slate-500"> · {meaning}</span>
              </span>
            );
            return (
              <li key={w.id} className={`flex items-center gap-3 px-4 py-2 ${on ? "bg-indigo-50" : "hover:bg-slate-50"}`}>
                {selecting ? (
                  <button
                    type="button"
                    className="flex min-w-0 flex-1 items-center gap-3 text-left"
                    onClick={() => toggle(w.id)}
                    aria-pressed={on}
                  >
                    <span
                      className={`flex h-5 w-5 shrink-0 items-center justify-center rounded border text-xs ${
                        on ? "border-indigo-600 bg-indigo-600 text-white" : "border-slate-300 bg-white"
                      }`}
                      aria-hidden
                    >
                      {on && "✓"}
                    </span>
                    <span className="min-w-0 flex-1">{word}</span>
                  </button>
                ) : (
                  <div className="min-w-0 flex-1">
                    <Link href={`/words/${w.id}`} className="block">
                      {word}
                    </Link>
                    {/* on a phone the decks go under the word */}
                    {decks.length > 0 && <div className="mt-1 flex flex-wrap gap-1 text-xs sm:hidden">{deckLinks}</div>}
                  </div>
                )}
                {decks.length > 0 && (
                  <div className="hidden max-w-[35%] shrink-0 flex-wrap justify-end gap-1 text-xs sm:flex">
                    {deckLinks}
                  </div>
                )}
                <MasteryBadge level={data?.masteryByWord[w.id] ?? "new"} />
                {w.analysis.cefr && (
                  <span className="w-7 shrink-0 text-center text-xs font-medium text-amber-700">{w.analysis.cefr}</span>
                )}
              </li>
            );
          })}
        </ul>
      )}

      {pages > 1 && (
        <nav className="flex items-center justify-between gap-2" aria-label="Phân trang">
          <button className="btn-ghost py-1.5 text-sm" disabled={current <= 1} onClick={() => goTo(current - 1)}>
            ‹ Trước
          </button>
          <span className="text-sm text-slate-500">
            Trang {current} / {pages}
          </span>
          <button className="btn-ghost py-1.5 text-sm" disabled={current >= pages} onClick={() => goTo(current + 1)}>
            Sau ›
          </button>
        </nav>
      )}

      {selecting && selected.size > 0 && (
        <div className="sticky bottom-20 z-10 sm:bottom-4">
          {picking ? (
            <div className="card space-y-3 shadow-lg">
              <div className="flex items-center justify-between">
                <h3 className="font-semibold">Thêm {selected.size} từ vào bộ thẻ</h3>
                <button
                  className="text-sm text-slate-400 hover:text-slate-600"
                  onClick={() => setPicking(false)}
                  aria-label="Đóng"
                >
                  ✕
                </button>
              </div>
              <DeckPicker
                decks={data?.decks ?? []}
                selected={deckIds}
                newNames={newDecks}
                onChange={(ids, ns) => {
                  setDeckIds(ids);
                  setNewDecks(ns);
                }}
              />
              <button
                className="btn-primary w-full"
                onClick={addToDecks}
                disabled={busy || (deckIds.length === 0 && newDecks.length === 0)}
              >
                {busy ? "Đang thêm…" : "Thêm vào bộ đã chọn"}
              </button>
            </div>
          ) : (
            <div className="flex items-center gap-2 rounded-2xl bg-slate-900 px-4 py-2 text-white shadow-lg">
              <span className="flex-1 text-sm">Đã chọn {selected.size} từ</span>
              <button className="btn-primary py-1.5 text-sm" onClick={() => setPicking(true)}>
                + Thêm vào bộ thẻ
              </button>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
