"use client";

import Link from "next/link";
import { useRouter, useSearchParams } from "next/navigation";
import { Suspense, useEffect, useRef, useState } from "react";
import { AnalysisView } from "@/components/AnalysisView";
import { DeckPicker, type DeckOption } from "@/components/DeckPicker";
import { api } from "@/lib/client";
import { manualPrompt, parseManualAnalysis } from "@/lib/prompts";
import type { Analysis } from "@/lib/types";

type AnalyzeResp = {
  analysis: Analysis;
  sharedId: string | null;
  inNotebook: boolean;
  reused: boolean;
  /** The AI fixed what was typed; the phrase box then holds the fixed version. */
  correction?: { from: string; to: string; note: string };
};

export default function AddPage() {
  return (
    <Suspense>
      <AddForm />
    </Suspense>
  );
}

function AddForm() {
  const params = useSearchParams();
  const router = useRouter();
  const [phrase, setPhrase] = useState(params.get("q") ?? "");
  const [context, setContext] = useState(params.get("context") ?? "");
  const [source, setSource] = useState(params.get("url") ?? "");
  const [showMore, setShowMore] = useState(Boolean(params.get("context") || params.get("url")));
  const [result, setResult] = useState<AnalyzeResp | null>(null);
  const [decks, setDecks] = useState<DeckOption[]>([]);
  /** opened from a deck page: the word goes in that deck */
  const deckParam = params.get("deck");
  const targetDeck = deckParam ? decks.find((d) => d.id === deckParam) : undefined;
  const [deckIds, setDeckIds] = useState<string[]>(deckParam ? [deckParam] : []);
  const [addedToDeck, setAddedToDeck] = useState(false);
  const [newDecks, setNewDecks] = useState<string[]>([]);
  const analysis = result?.analysis ?? null;
  const [busy, setBusy] = useState<"" | "analyze" | "save">("");
  const [error, setError] = useState("");
  /** copy-and-paste fallback for when every AI key fails */
  const [manual, setManual] = useState(false);
  const autoRan = useRef(false);

  async function analyze(force = false) {
    if (!phrase.trim()) return;
    setBusy("analyze");
    setError("");
    setResult(null);
    setAddedToDeck(false);
    try {
      const r = await api<AnalyzeResp>("/api/analyze", { body: { phrase, context, force } });
      setResult(r);
      setManual(false);
      if (r.correction) setPhrase(r.correction.to);
    } catch (e) {
      setError((e as Error).message);
      setManual(true);
    } finally {
      setBusy("");
    }
  }

  /** A result pasted from a chat AI: shown and saved like one from the server. */
  function applyManual(out: ReturnType<typeof parseManualAnalysis>) {
    const { corrected_input, correction_note_vi, ...a } = out;
    const typed = phrase.trim();
    const fixed = corrected_input.trim();
    const changed = fixed && fixed.toLowerCase() !== typed.toLowerCase();
    setResult({
      analysis: a,
      sharedId: null,
      inNotebook: false,
      reused: false,
      correction: changed ? { from: typed, to: fixed, note: correction_note_vi.trim() } : undefined,
    });
    if (changed) setPhrase(fixed);
    setError("");
    setManual(false);
    setAddedToDeck(false);
  }

  async function save() {
    if (!result) return;
    setBusy("save");
    setError("");
    try {
      await api("/api/words", {
        body: {
          phrase: phrase.trim(),
          sharedId: result.sharedId ?? undefined,
          // a reused analysis is already stored; a fresh one is sent so its context explanation is kept
          analysis: result.reused ? undefined : result.analysis,
          context,
          source_url: source,
          deckIds,
          newDecks,
        },
      });
      setNewDecks([]);
      api<{ decks: DeckOption[] }>("/api/decks").then((r) => setDecks(r.decks)).catch(() => {});
      setPhrase("");
      setContext("");
      setSource("");
      setResult(null);
      if (deckParam) {
        setDeckIds([deckParam]);
        router.replace(`/add?deck=${deckParam}&saved=1`);
      } else {
        router.replace("/add?saved=1");
      }
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy("");
    }
  }

  /** The word is already in my notebook: just put it in the deck this page was opened from. */
  async function addExistingToDeck() {
    if (!result?.sharedId || !deckParam) return;
    setBusy("save");
    setError("");
    try {
      await api(`/api/decks/${deckParam}`, { method: "PATCH", body: { addWordIds: [result.sharedId] } });
      setAddedToDeck(true);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy("");
    }
  }

  useEffect(() => {
    api<{ decks: DeckOption[] }>("/api/decks")
      .then((r) => setDecks(r.decks))
      .catch(() => {});
  }, []);

  useEffect(() => {
    if (!autoRan.current && params.get("q")) {
      autoRan.current = true;
      analyze();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const saved = params.get("saved") === "1" && !analysis && !phrase;

  return (
    <div className="space-y-5">
      <form
        className="card space-y-3"
        onSubmit={(e) => {
          e.preventDefault();
          analyze();
        }}
      >
        <h1 className="text-lg font-bold">Thêm từ / cụm từ</h1>
        {deckParam && (
          <p className="flex items-center justify-between gap-2 rounded-xl bg-indigo-50 px-3 py-2 text-sm text-indigo-900">
            <span className="min-w-0 truncate">
              Thêm vào bộ <b>{targetDeck?.name ?? "…"}</b>
            </span>
            <Link href={`/decks/${deckParam}`} className="shrink-0 font-medium text-indigo-600">
              ← Về bộ
            </Link>
          </p>
        )}
        {saved && (
          <p className="rounded-xl bg-emerald-50 px-3 py-2 text-emerald-800">
            ✓ Đã lưu{targetDeck ? ` vào bộ “${targetDeck.name}”` : ""}. Thẻ đầu tiên sẽ xuất hiện trong mục Ôn tập.
          </p>
        )}
        <textarea
          className="input min-h-[3rem] resize-y"
          rows={2}
          placeholder='Dán từ hoặc cụm từ, vd: "follow in the footsteps of"'
          value={phrase}
          onChange={(e) => setPhrase(e.target.value)}
          autoCapitalize="none"
          autoFocus={!params.get("q")}
        />
        {showMore ? (
          <div className="space-y-3">
            <textarea
              className="input resize-y text-sm"
              rows={2}
              placeholder="(Tuỳ chọn) Câu gốc trong video, AI sẽ giải thích nghĩa theo đúng ngữ cảnh"
              value={context}
              onChange={(e) => setContext(e.target.value)}
            />
            <input
              className="input text-sm"
              placeholder="(Tuỳ chọn) Link YouTube, nên có thời điểm (Chia sẻ → Bắt đầu tại…)"
              value={source}
              onChange={(e) => setSource(e.target.value)}
              inputMode="url"
            />
          </div>
        ) : (
          <button type="button" className="text-sm font-medium text-indigo-600" onClick={() => setShowMore(true)}>
            + Thêm câu gốc và link video
          </button>
        )}
        <button className="btn-primary w-full" disabled={!phrase.trim() || busy !== ""}>
          {busy === "analyze" ? "AI đang phân tích…" : "Phân tích bằng AI"}
        </button>
        {!manual && (
          <button
            type="button"
            className="block w-full text-center text-xs text-slate-500 hover:text-slate-700"
            onClick={() => setManual(true)}
          >
            AI trong app lỗi? Dùng ChatGPT / Gemini bên ngoài rồi dán kết quả
          </button>
        )}
      </form>

      {error && (
        <div className="whitespace-pre-line rounded-xl bg-red-50 px-4 py-3 text-red-700">
          {error}
          {/API key|model/i.test(error) && (
            <>
              {" "}
              <Link href="/settings" className="font-semibold underline">
                Mở Cài đặt
              </Link>
            </>
          )}
        </div>
      )}

      {manual && busy !== "analyze" && (
        <ManualPaste phrase={phrase} context={context} onUse={applyManual} onClose={() => setManual(false)} />
      )}

      {busy === "analyze" && (
        <div className="card animate-pulse space-y-3">
          <div className="h-7 w-2/3 rounded bg-slate-200" />
          <div className="h-4 w-1/3 rounded bg-slate-100" />
          <div className="h-5 w-full rounded bg-slate-100" />
          <div className="h-5 w-5/6 rounded bg-slate-100" />
        </div>
      )}

      {result && analysis && (
        <>
          {result.correction && (
            <div className="rounded-xl bg-sky-50 px-4 py-3 text-sm text-sky-900">
              <p>
                ✏️ AI đã sửa: <s className="text-sky-700/70">{result.correction.from}</s> →{" "}
                <b>{result.correction.to}</b>
              </p>
              {result.correction.note && <p className="mt-1 text-sky-800">{result.correction.note}</p>}
              {phrase.trim() === result.correction.to && (
                <button
                  type="button"
                  className="mt-1 font-medium text-sky-700 underline"
                  onClick={() => setPhrase(result.correction!.from)}
                >
                  Giữ nguyên bản tôi gõ
                </button>
              )}
            </div>
          )}
          {result.inNotebook ? (
            <p className="rounded-xl bg-amber-50 px-4 py-3 text-amber-800">
              Cụm này đã có trong sổ của bạn.{" "}
              <Link href={`/words/${result.sharedId}`} className="font-semibold underline">
                Xem bản đã lưu
              </Link>
              {deckParam &&
                (addedToDeck ? (
                  <span className="mt-1 block font-medium text-emerald-700">
                    ✓ Đã thêm vào bộ “{targetDeck?.name}”
                  </span>
                ) : (
                  <button
                    type="button"
                    className="btn-primary mt-2 w-full"
                    onClick={addExistingToDeck}
                    disabled={busy !== ""}
                  >
                    {busy === "save" ? "Đang thêm…" : `+ Thêm vào bộ “${targetDeck?.name ?? ""}”`}
                  </button>
                ))}
            </p>
          ) : (
            result.reused && (
              <p className="rounded-xl bg-emerald-50 px-4 py-3 text-sm text-emerald-800">
                Cụm này đã có người phân tích nên hiện ngay, không tốn lượt AI của bạn.
                {context.trim() && " Bấm “Phân tích lại” nếu muốn AI giải thích theo câu của bạn."}
              </p>
            )
          )}
          <article className="card">
            <AnalysisView a={analysis} context={context} sourceUrl={source} />
          </article>
          {!result.inNotebook && (
            <section className="card space-y-2">
              <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-500">
                Bộ thẻ
              </h3>
              <DeckPicker
                decks={decks}
                selected={deckIds}
                newNames={newDecks}
                onChange={(ids, ns) => {
                  setDeckIds(ids);
                  setNewDecks(ns);
                }}
              />
            </section>
          )}
          <div className="sticky bottom-20 z-10 flex gap-2 sm:bottom-4">
            <button className="btn-ghost flex-1" onClick={() => analyze(true)} disabled={busy !== ""}>
              Phân tích lại
            </button>
            {!result.inNotebook && (
              <button className="btn-primary flex-[2]" onClick={save} disabled={busy !== ""}>
                {busy === "save" ? "Đang lưu…" : "Lưu & bắt đầu ôn"}
              </button>
            )}
          </div>
        </>
      )}
    </div>
  );
}

/** Copy a prompt into any chat AI, paste its JSON back: works when every API key fails. */
function ManualPaste({
  phrase,
  context,
  onUse,
  onClose,
}: {
  phrase: string;
  context: string;
  onUse: (out: ReturnType<typeof parseManualAnalysis>) => void;
  onClose: () => void;
}) {
  const [pasted, setPasted] = useState("");
  const [copied, setCopied] = useState(false);
  const [showPrompt, setShowPrompt] = useState(false);
  const [err, setErr] = useState("");
  const prompt = manualPrompt(phrase, context);

  async function copy() {
    try {
      await navigator.clipboard.writeText(prompt);
      setCopied(true);
    } catch {
      setShowPrompt(true); // let the user select it by hand
    }
  }

  function apply(text = pasted) {
    try {
      onUse(parseManualAnalysis(text));
    } catch (e) {
      setErr((e as Error).message);
    }
  }

  /** Reads the AI's reply straight from the clipboard and uses it. */
  async function pasteFromClipboard() {
    setErr("");
    let text = "";
    try {
      text = await navigator.clipboard.readText();
    } catch {
      setErr("Trình duyệt không cho đọc clipboard. Hãy dán (Ctrl+V / giữ để dán) vào ô bên dưới.");
      return;
    }
    if (!text.trim()) {
      setErr("Clipboard đang trống. Hãy copy câu trả lời của AI trước.");
      return;
    }
    setPasted(text);
    apply(text);
  }

  return (
    <section className="card space-y-3">
      <div className="flex items-start justify-between gap-2">
        <h2 className="font-semibold">Tự lấy kết quả từ AI bên ngoài</h2>
        <button type="button" className="text-sm text-slate-400 hover:text-slate-600" onClick={onClose} aria-label="Đóng">
          ✕
        </button>
      </div>
      <ol className="list-decimal space-y-1 pl-5 text-sm text-slate-600">
        <li>Copy prompt (đã có sẵn từ và câu gốc của bạn).</li>
        <li>Dán vào ChatGPT, Gemini hoặc Claude trên web, gửi đi.</li>
        <li>Copy toàn bộ câu trả lời (JSON), quay lại đây bấm “Dán kết quả”.</li>
      </ol>
      <div className="flex gap-2">
        <button type="button" className="btn-primary flex-1 whitespace-nowrap" onClick={copy} disabled={!phrase.trim()}>
          {copied ? "✓ Đã copy" : "📋 Copy prompt"}
        </button>
        <button type="button" className="btn-primary flex-1 whitespace-nowrap" onClick={pasteFromClipboard}>
          📥 Dán kết quả
        </button>
      </div>
      <button
        type="button"
        className="text-sm font-medium text-indigo-600"
        onClick={() => setShowPrompt((v) => !v)}
        disabled={!phrase.trim()}
      >
        {showPrompt ? "Ẩn prompt" : "Xem prompt"}
      </button>
      {!phrase.trim() && <p className="text-sm text-amber-700">Nhập từ hoặc cụm từ ở trên trước.</p>}
      {showPrompt && (
        <textarea
          className="input h-48 resize-y font-mono text-xs"
          readOnly
          value={prompt}
          onFocus={(e) => e.currentTarget.select()}
        />
      )}
      <textarea
        className="input min-h-[6rem] resize-y font-mono text-xs"
        placeholder='Hoặc dán tay câu trả lời của AI vào đây, ví dụ { "headword": … }'
        value={pasted}
        onChange={(e) => {
          setPasted(e.target.value);
          setErr("");
        }}
      />
      {err && <p className="rounded-xl bg-red-50 px-3 py-2 text-sm text-red-700">{err}</p>}
      <button type="button" className="btn-ghost w-full" onClick={() => apply()} disabled={!pasted.trim()}>
        Dùng kết quả này
      </button>
    </section>
  );
}
