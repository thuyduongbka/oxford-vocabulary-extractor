"use client";

import Link from "next/link";
import { useRouter, useSearchParams } from "next/navigation";
import { Suspense, useEffect, useRef, useState } from "react";
import { AnalysisView } from "@/components/AnalysisView";
import { api } from "@/lib/client";
import type { Analysis, Word } from "@/lib/types";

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
  const [analysis, setAnalysis] = useState<Analysis | null>(null);
  const [existingId, setExistingId] = useState<string | null>(null);
  const [busy, setBusy] = useState<"" | "analyze" | "save">("");
  const [error, setError] = useState("");
  const autoRan = useRef(false);

  async function analyze() {
    if (!phrase.trim()) return;
    setBusy("analyze");
    setError("");
    setAnalysis(null);
    try {
      const r = await api<{ analysis: Analysis; existingId: string | null }>("/api/analyze", {
        body: { phrase, context },
      });
      setAnalysis(r.analysis);
      setExistingId(r.existingId);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy("");
    }
  }

  async function save() {
    if (!analysis) return;
    setBusy("save");
    setError("");
    try {
      await api<{ word: Word }>("/api/words", {
        body: { phrase: phrase.trim(), analysis, context, source_url: source },
      });
      setPhrase("");
      setContext("");
      setSource("");
      setAnalysis(null);
      setExistingId(null);
      router.replace("/add?saved=1");
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy("");
    }
  }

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
        {saved && (
          <p className="rounded-xl bg-emerald-50 px-3 py-2 text-emerald-800">
            ✓ Đã lưu. Thẻ đầu tiên sẽ xuất hiện trong mục Ôn tập.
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
      </form>

      {error && (
        <div className="rounded-xl bg-red-50 px-4 py-3 text-red-700">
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

      {busy === "analyze" && (
        <div className="card animate-pulse space-y-3">
          <div className="h-7 w-2/3 rounded bg-slate-200" />
          <div className="h-4 w-1/3 rounded bg-slate-100" />
          <div className="h-5 w-full rounded bg-slate-100" />
          <div className="h-5 w-5/6 rounded bg-slate-100" />
        </div>
      )}

      {analysis && (
        <>
          {existingId && (
            <p className="rounded-xl bg-amber-50 px-4 py-3 text-amber-800">
              Cụm này đã có trong sổ.{" "}
              <Link href={`/words/${existingId}`} className="font-semibold underline">
                Xem bản đã lưu
              </Link>
            </p>
          )}
          <article className="card">
            <AnalysisView a={analysis} context={context} sourceUrl={source} />
          </article>
          <div className="sticky bottom-20 z-10 flex gap-2 sm:bottom-4">
            <button className="btn-ghost flex-1" onClick={analyze} disabled={busy !== ""}>
              Phân tích lại
            </button>
            <button className="btn-primary flex-[2]" onClick={save} disabled={busy !== ""}>
              {busy === "save" ? "Đang lưu…" : "Lưu & bắt đầu ôn"}
            </button>
          </div>
        </>
      )}
    </div>
  );
}
