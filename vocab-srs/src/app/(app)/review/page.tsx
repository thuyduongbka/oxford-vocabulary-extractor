"use client";

import Link from "next/link";
import { useSearchParams } from "next/navigation";
import { useCallback, useEffect, useRef, useState } from "react";
import { AnalysisView } from "@/components/AnalysisView";
import { SpeakButton } from "@/components/SpeakButton";
import { api, speak, youtubeLabel } from "@/lib/client";
import type { CardRow, Grade, Word } from "@/lib/types";

interface Item {
  card: CardRow;
  word: Word;
  intervals: Record<number, string>;
}

const RATINGS = [
  // cls: normal; solid: the rating Enter picks
  { value: 1, label: "Quên", cls: "bg-red-50 text-red-700 ring-red-200 hover:bg-red-100", solid: "bg-red-600 text-white ring-red-600 hover:bg-red-700" },
  { value: 2, label: "Khó", cls: "bg-orange-50 text-orange-700 ring-orange-200 hover:bg-orange-100", solid: "bg-orange-500 text-white ring-orange-500 hover:bg-orange-600" },
  { value: 3, label: "Nhớ", cls: "bg-emerald-50 text-emerald-700 ring-emerald-200 hover:bg-emerald-100", solid: "bg-emerald-600 text-white ring-emerald-600 hover:bg-emerald-700" },
  { value: 4, label: "Dễ", cls: "bg-sky-50 text-sky-700 ring-sky-200 hover:bg-sky-100", solid: "bg-sky-600 text-white ring-sky-600 hover:bg-sky-700" },
];

const KIND_LABEL = {
  recognition: "Nhớ nghĩa",
  cloze: "Điền vào chỗ trống",
  production: "Dịch sang tiếng Anh",
} as const;

function norm(s: string) {
  return s.toLowerCase().replace(/[’']/g, "'").replace(/[^a-z0-9' ]/g, " ").replace(/\s+/g, " ").trim();
}

export default function ReviewPage() {
  const [queue, setQueue] = useState<Item[] | null>(null);
  // answered cards in short-term learning: they rejoin the queue when due (FSRS learning steps)
  const [waiting, setWaiting] = useState<Item[]>([]);
  const [doneCount, setDoneCount] = useState(0);
  // answers made today before this page opened (from the server), for the progress bar
  const [doneBefore, setDoneBefore] = useState(0);
  const doneRef = useRef(0); // doneCount, readable inside load()
  const [toast, setToast] = useState("");
  const [error, setError] = useState("");
  const [now, setNow] = useState(() => Date.now());
  // opened from a notification: start with that card
  const params = useSearchParams();
  const firstCard = params.get("card");
  // ?deck=<id>: review only that deck
  const deckId = params.get("deck");
  const [deck, setDeck] = useState<{ id: string; name: string } | null>(null);

  // new cards that are due but held back by the daily limit
  const [newWaiting, setNewWaiting] = useState(0);
  const [newPerDay, setNewPerDay] = useState(0);
  const [loadingMore, setLoadingMore] = useState(false);
  // the "Thẻ hôm nay" list under the progress bar
  const [showToday, setShowToday] = useState(false);

  /** extra: how many new cards to allow beyond today's limit ("Học thêm") */
  const load = useCallback((extra = 0) => {
    const qs = new URLSearchParams();
    if (deckId) qs.set("deck", deckId);
    if (extra > 0) qs.set("extra", String(extra));
    api<{
      items: Item[];
      deck: { id: string; name: string } | null;
      summary: { reviewedToday: number };
      newWaiting: number;
      newPerDay: number;
    }>(`/api/review${qs.size ? `?${qs}` : ""}`)
      .then((r) => {
        setError("");
        setDeck(r.deck);
        setNewWaiting(r.newWaiting);
        setNewPerDay(r.newPerDay);
        // the server count already includes this page's answers
        setDoneBefore(Math.max(0, r.summary.reviewedToday - doneRef.current));
        const i = r.items.findIndex((it) => it.card.id === firstCard);
        setQueue(i > 0 ? [r.items[i], ...r.items.slice(0, i), ...r.items.slice(i + 1)] : r.items);
      })
      .catch((e) => setError(e.message))
      .finally(() => setLoadingMore(false));
  }, [firstCard, deckId]);

  useEffect(() => load(), [load]);

  // move waiting cards back into the queue once they are due
  useEffect(() => {
    if (waiting.length === 0) return;
    const t = setInterval(() => {
      const t0 = Date.now();
      setNow(t0);
      const ready = waiting.filter((it) => new Date(it.card.due).getTime() <= t0);
      if (ready.length) {
        setWaiting((w) => w.filter((it) => !ready.includes(it)));
        setQueue((q) => [...(q ?? []), ...ready]);
      }
    }, 5000);
    return () => clearInterval(t);
  }, [waiting]);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(""), 3500);
    return () => clearTimeout(t);
  }, [toast]);

  async function answer(item: Item, rating: number) {
    // Optimistic: move on immediately, sync in the background.
    setQueue((q) => (q ? q.slice(1) : q));
    setDoneCount((n) => n + 1);
    doneRef.current += 1;
    setToast(`“${item.word.analysis.headword}” gặp lại sau ${item.intervals[rating]}`);
    try {
      const r = await api<{ card: CardRow; intervals: Record<number, string> }>("/api/review", {
        body: { cardId: item.card.id, rating },
      });
      // Cards in short-term learning (due within 20 min) come back later in this session, once due.
      const dueIn = new Date(r.card.due).getTime() - Date.now();
      if (dueIn < 20 * 60_000) {
        setNow(Date.now());
        setWaiting((w) => [...w, { ...item, card: r.card, intervals: r.intervals }]);
      }
    } catch (e) {
      setError(`Chưa lưu được kết quả: ${(e as Error).message}`);
    }
  }

  function reviewWaitingNow() {
    setQueue((q) => [...(q ?? []), ...waiting]);
    setWaiting([]);
  }

  const toastEl = toast && (
    <p className="fixed inset-x-0 bottom-24 z-30 mx-auto w-fit max-w-[90%] rounded-full bg-slate-900/90 px-4 py-2 text-center text-sm text-white shadow-lg sm:bottom-6">
      ↻ {toast}
    </p>
  );

  // Today's progress: answers so far out of answers so far + cards left. A card that comes back
  // (short-term learning) adds one more answer to do, so the total grows.
  const doneToday = doneBefore + doneCount;
  const totalToday = doneToday + (queue?.length ?? 0) + waiting.length;
  const progressEl = totalToday > 0 && (
    <div className="space-y-1">
      <div className="flex items-baseline justify-between gap-2 text-sm text-slate-500">
        <span>
          Hôm nay: <b className="text-slate-900">{doneToday}</b>/{totalToday} lượt
        </span>
        <span className="flex items-baseline gap-3">
          <span>
            còn {queue?.length ?? 0}
            {waiting.length > 0 && ` · ${waiting.length} chờ quay lại`}
          </span>
          <button
            className="font-medium text-indigo-600 hover:text-indigo-700"
            onClick={() => setShowToday((v) => !v)}
            aria-expanded={showToday}
          >
            {showToday ? "Ẩn danh sách" : "📋 Thẻ hôm nay"}
          </button>
        </span>
      </div>
      <div className="h-2 overflow-hidden rounded-full bg-slate-200">
        <div
          className="h-full rounded-full bg-indigo-500 transition-[width] duration-500"
          style={{ width: `${(doneToday / totalToday) * 100}%` }}
        />
      </div>
      {showToday && <TodayCards queue={queue ?? []} waiting={waiting} now={now} doneCount={doneCount} />}
    </div>
  );

  if (error && !queue) {
    return <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>;
  }
  if (!queue) {
    return <div className="card h-64 animate-pulse" />;
  }
  if (queue.length === 0 && waiting.length > 0) {
    const next = Math.min(...waiting.map((it) => new Date(it.card.due).getTime()));
    const sec = Math.max(0, Math.ceil((next - now) / 1000));
    return (
      <div className="space-y-4">
      {progressEl}
      <div className="card space-y-3 text-center">
        {toastEl}
        <p className="text-5xl">⏳</p>
        <p className="text-lg font-semibold">
          {waiting.length} thẻ đang chờ quay lại
        </p>
        <p className="text-slate-500">
          Thẻ mới học sẽ được hỏi lại sau ít phút để nhớ chắc hơn. Thẻ tiếp theo quay lại sau khoảng{" "}
          <b className="text-slate-900">{sec >= 60 ? `${Math.ceil(sec / 60)} phút` : `${sec} giây`}</b>; trang này tự
          hiện thẻ khi đến lúc.
        </p>
        <button className="btn-ghost" onClick={reviewWaitingNow}>
          Ôn luôn bây giờ
        </button>
      </div>
      </div>
    );
  }
  if (queue.length === 0) {
    return (
      <div className="space-y-4">
      {progressEl}
      <div className="card space-y-3 text-center">
        <p className="text-5xl">🎉</p>
        <p className="text-lg font-semibold">{doneCount > 0 ? `Xong! Bạn đã ôn ${doneCount} thẻ.` : "Hiện chưa có thẻ nào cần ôn."}</p>
        {newWaiting > 0 ? (
          <p className="text-slate-500">
            Còn <b className="text-slate-900">{newWaiting}</b> thẻ mới đang chờ vì mỗi ngày chỉ học {newPerDay} thẻ mới
            (đổi trong Cài đặt). Muốn học tiếp thì bấm Học thêm.
          </p>
        ) : (
          <p className="text-slate-500">Thẻ tiếp theo sẽ đến hạn theo lịch. App sẽ gửi thông báo khi tới giờ ôn.</p>
        )}
        <div className="flex flex-wrap justify-center gap-2">
          {newWaiting > 0 && (
            <button
              className="btn-primary"
              onClick={() => {
                setLoadingMore(true);
                load(10);
              }}
              disabled={loadingMore}
            >
              {loadingMore ? "Đang tải…" : `Học thêm ${Math.min(10, newWaiting)} thẻ mới`}
            </button>
          )}
          <Link href="/add" className={newWaiting > 0 ? "btn-ghost" : "btn-primary"}>
            Thêm từ mới
          </Link>
          <button className="btn-ghost" onClick={() => load()}>
            Tải lại
          </button>
        </div>
      </div>
      </div>
    );
  }

  const item = queue[0];
  return (
    <div className="space-y-4">
      {deck && (
        <div className="flex items-center justify-between rounded-xl bg-indigo-50 px-3 py-2 text-sm text-indigo-900">
          <span>
            Đang ôn bộ <b>{deck.name}</b>
          </span>
          <Link href="/review" className="font-medium text-indigo-600">
            Ôn tất cả
          </Link>
        </div>
      )}
      {progressEl}
      <div className="flex justify-end">
        <span className="rounded-full bg-slate-200/70 px-2.5 py-0.5 text-xs font-medium text-slate-600">{KIND_LABEL[item.card.kind]}</span>
      </div>
      {error && <p className="rounded-xl bg-red-50 px-4 py-2 text-sm text-red-700">{error}</p>}
      {toastEl}
      <ReviewCard key={`${item.card.id}-${doneCount}`} item={item} onAnswer={(r) => answer(item, r)} />
    </div>
  );
}

function ReviewCard({ item, onAnswer }: { item: Item; onAnswer: (rating: number) => void }) {
  const { card, word } = item;
  const a = word.analysis;
  const [revealed, setRevealed] = useState(false);
  const [typed, setTyped] = useState("");
  const [grade, setGrade] = useState<Grade | null>(null);
  const [grading, setGrading] = useState(false);
  const [gradeError, setGradeError] = useState("");

  const typing = card.kind !== "recognition";
  const expected = card.kind === "cloze" ? a.cloze.answer : a.production.answer_en;
  const exactMatch = typing && typed.trim() !== "" && norm(typed) === norm(expected);
  // A typed answer that does not match makes "Quên" the Enter default, unless the AI grades it right or almost right.
  // The rating Enter picks on a typed card: Nhớ when right, Khó when the AI says almost, Quên otherwise.
  const defaultRating = !typing
    ? null
    : exactMatch || grade?.verdict === "correct"
      ? 3
      : grade?.verdict === "almost"
        ? 2
        : 1;
  const defaultNote = !typing
    ? ""
    : exactMatch
      ? "Gõ đúng"
      : grade?.verdict === "correct"
        ? "AI chấm đúng"
        : grade?.verdict === "almost"
          ? "AI chấm gần đúng"
          : typed.trim()
            ? "Gõ sai"
            : "Chưa gõ";

  useEffect(() => {
    if (card.kind === "recognition") speak(a.headword);
  }, [card.kind, a.headword]);

  // Keyboard shortcuts on desktop: Space/Enter to reveal, 1-4 to rate, Enter for "Quên" when a typed answer is wrong.
  useEffect(() => {
    function onKey(e: KeyboardEvent) {
      if ((e.target as HTMLElement)?.tagName === "TEXTAREA" || (e.target as HTMLElement)?.tagName === "INPUT") return;
      if (!revealed && (e.key === " " || e.key === "Enter")) {
        e.preventDefault();
        setRevealed(true);
      } else if (revealed && defaultRating && e.key === "Enter" && (e.target as HTMLElement)?.tagName !== "BUTTON") {
        e.preventDefault();
        onAnswer(defaultRating);
      } else if (revealed && ["1", "2", "3", "4"].includes(e.key)) {
        // Without this the digit is typed into the next card's input, which takes focus right away.
        e.preventDefault();
        onAnswer(Number(e.key));
      }
    }
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [revealed, defaultRating, onAnswer]);

  function reveal() {
    setRevealed(true);
    if (card.kind === "cloze") speak(a.cloze.sentence.replace(/_{2,}/, a.cloze.answer));
    if (card.kind === "production") speak(a.production.answer_en);
  }

  async function askAI() {
    setGrading(true);
    setGradeError("");
    try {
      const task =
        card.kind === "cloze"
          ? `Fill in the blank: ${a.cloze.sentence}`
          : `Translate into English using the target phrase: ${a.production.prompt_vi}`;
      const r = await api<{ grade: Grade }>("/api/grade", {
        body: { phrase: a.headword, task, expected, answer: typed },
      });
      setGrade(r.grade);
    } catch (e) {
      setGradeError((e as Error).message);
    } finally {
      setGrading(false);
    }
  }

  return (
    <div className="space-y-4">
      <article className="card space-y-4">
        {/* ---------- Front ---------- */}
        {card.kind === "recognition" && (
          <div className="space-y-3 py-4 text-center">
            <div className="flex items-center justify-center gap-1">
              <h2 className="text-3xl font-bold">{a.headword}</h2>
              <SpeakButton text={a.headword} />
            </div>
            {a.ipa && <p className="font-mono text-slate-500">{a.ipa}</p>}
            {word.context && <p className="mx-auto max-w-md italic text-slate-600">“{word.context}”</p>}
            {!revealed && <p className="pt-2 text-sm text-slate-400">Cụm này nghĩa là gì? Nghĩ trong đầu rồi bấm Xem đáp án.</p>}
          </div>
        )}

        {card.kind === "cloze" && (
          <div className="space-y-3 py-2">
            <p className="text-xl leading-relaxed">
              {a.cloze.sentence.split(/_{2,}/).map((part, i, arr) => (
                <span key={i}>
                  {part}
                  {i < arr.length - 1 &&
                    (revealed ? (
                      <span className="rounded bg-emerald-100 px-1 font-semibold text-emerald-800">{a.cloze.answer}</span>
                    ) : (
                      <span className="inline-block w-24 border-b-2 border-indigo-400 align-baseline">&nbsp;</span>
                    ))}
                </span>
              ))}
            </p>
            <p className="text-slate-500">🇻🇳 {a.cloze.hint_vi}</p>
          </div>
        )}

        {card.kind === "production" && (
          <div className="space-y-2 py-2">
            <p className="text-sm text-slate-500">Dịch sang tiếng Anh, dùng cụm đã học:</p>
            <p className="text-xl font-medium leading-relaxed">{a.production.prompt_vi}</p>
            <p className="text-sm text-slate-400">Gợi ý: {a.headword.split(" ").map((w, i) => (i === 0 ? w : w[0] + "…")).join(" ")}</p>
          </div>
        )}

        {typing && (
          <textarea
            className="input resize-none"
            rows={card.kind === "production" ? 3 : 1}
            placeholder={card.kind === "cloze" ? "Gõ phần còn thiếu…" : "Gõ câu tiếng Anh của bạn…"}
            value={typed}
            onChange={(e) => setTyped(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.shiftKey && !revealed) {
                e.preventDefault();
                reveal();
              }
            }}
            autoCapitalize="none"
            autoFocus
            disabled={revealed}
          />
        )}

        {/* ---------- Back ---------- */}
        {revealed && (
          <div className="space-y-4 border-t border-slate-100 pt-4">
            {typing && (
              <div className="space-y-2">
                {typed.trim() && (
                  <p className={exactMatch ? "font-semibold text-emerald-700" : "text-slate-600"}>
                    {exactMatch ? "✓ Chính xác!" : <>Bạn viết: <span className="font-medium text-slate-900">{typed}</span></>}
                  </p>
                )}
                <div className="flex items-start gap-1 rounded-xl bg-emerald-50 px-3 py-2">
                  <p className="flex-1 font-medium text-emerald-900">
                    {card.kind === "cloze" ? a.cloze.sentence.replace(/_{2,}/, a.cloze.answer) : a.production.answer_en}
                  </p>
                  <SpeakButton text={card.kind === "cloze" ? a.cloze.sentence.replace(/_{2,}/, a.cloze.answer) : a.production.answer_en} />
                </div>
                {typed.trim() && !exactMatch && !grade && (
                  <button className="btn-ghost w-full text-sm" onClick={askAI} disabled={grading}>
                    {grading ? "AI đang chấm…" : "🤖 Nhờ AI chấm câu của tôi"}
                  </button>
                )}
                {gradeError && <p className="whitespace-pre-line text-sm text-red-600">{gradeError}</p>}
                {grade && (
                  <div
                    className={`space-y-1 rounded-xl px-3 py-2 ${
                      grade.verdict === "correct"
                        ? "bg-emerald-50 text-emerald-900"
                        : grade.verdict === "almost"
                          ? "bg-amber-50 text-amber-900"
                          : "bg-red-50 text-red-900"
                    }`}
                  >
                    <p className="font-semibold">
                      {grade.verdict === "correct" ? "✓ Đúng rồi" : grade.verdict === "almost" ? "≈ Gần đúng" : "✗ Chưa đúng"}
                    </p>
                    <p>{grade.feedback_vi}</p>
                    {grade.verdict !== "correct" && <p className="text-sm">Sửa lại: <i>{grade.corrected}</i></p>}
                  </div>
                )}
              </div>
            )}

            <div>
              {card.kind !== "recognition" && (
                <div className="mb-3 flex items-center gap-1">
                  <h2 className="text-xl font-bold">{a.headword}</h2>
                  <SpeakButton text={a.headword} />
                </div>
              )}
              <AnalysisView
                a={a}
                compact
                context={card.kind === "recognition" ? null : word.context}
                sourceUrl={card.kind === "recognition" ? null : word.source_url}
              />
              {card.kind === "recognition" && word.source_url && youtubeLabel(word.source_url) && (
                <a href={word.source_url} target="_blank" rel="noreferrer" className="mt-3 inline-block text-sm font-medium text-indigo-600">
                  ▶ {youtubeLabel(word.source_url)}
                </a>
              )}
            </div>
          </div>
        )}
      </article>

      {/* ---------- Actions ---------- */}
      <div className="sticky bottom-20 z-10 sm:bottom-4">
        {!revealed ? (
          <button className="btn-primary w-full py-3.5 text-lg shadow-lg" onClick={reveal}>
            Xem đáp án
          </button>
        ) : (
          <div className="space-y-1 rounded-2xl bg-white/90 p-1 shadow-lg backdrop-blur">
            <div className="grid grid-cols-4 gap-2">
              {RATINGS.map((r) => (
                <button
                  key={r.value}
                  onClick={() => onAnswer(r.value)}
                  className={`relative flex flex-col items-center rounded-xl py-2.5 font-semibold ring-1 ${
                    r.value === defaultRating ? r.solid : r.cls
                  }`}
                >
                  <kbd className="absolute left-1.5 top-1 hidden font-mono text-[10px] font-normal opacity-60 sm:block">{r.value}</kbd>
                  {r.label}
                  <span className="text-xs font-normal opacity-80">{item.intervals[r.value]}</span>
                </button>
              ))}
            </div>
            {defaultRating && (
              <p className="px-2 pb-1 text-center text-xs text-slate-500">
                {defaultNote} nên Enter sẽ chọn {RATINGS[defaultRating - 1].label}; vẫn bấm được mức khác.
              </p>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

interface Reviewed {
  cardId: string;
  kind: CardRow["kind"];
  wordId: string;
  headword: string;
  meaning_vi: string;
  times: number;
  lastRating: number;
  lastAt: string;
}

/** Today's cards at a glance: still to do, coming back soon, and already reviewed (from the server). */
function TodayCards({ queue, waiting, now, doneCount }: { queue: Item[]; waiting: Item[]; now: number; doneCount: number }) {
  const [tab, setTab] = useState<"left" | "waiting" | "done">(queue.length ? "left" : "done");
  const [done, setDone] = useState<Reviewed[] | null>(null);
  const [error, setError] = useState("");

  // reload the reviewed list after every answer, while the panel is open
  useEffect(() => {
    let live = true;
    api<{ items: Reviewed[] }>("/api/review/today")
      .then((r) => live && setDone(r.items))
      .catch((e) => live && setError(e.message));
    return () => {
      live = false;
    };
  }, [doneCount]);

  const tabs = [
    { id: "left" as const, label: "Còn lại", n: queue.length },
    { id: "waiting" as const, label: "Chờ quay lại", short: "Chờ", n: waiting.length },
    { id: "done" as const, label: "Đã ôn", n: done?.length ?? null },
  ];
  const when = (iso: string) => {
    const sec = Math.max(0, Math.ceil((new Date(iso).getTime() - now) / 1000));
    return sec >= 60 ? `sau ${Math.ceil(sec / 60)} phút` : sec > 0 ? `sau ${sec} giây` : "sắp tới";
  };
  const time = (iso: string) => new Date(iso).toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });

  const row = (key: string, headword: string, meaning: string, kind: CardRow["kind"], right: React.ReactNode) => (
    <li key={key} className="flex items-center gap-3 px-3 py-2">
      <div className="min-w-0 flex-1">
        <p className="truncate text-sm font-medium text-slate-900">{headword}</p>
        <p className="truncate text-xs text-slate-500">
          {KIND_LABEL[kind]} · {meaning}
        </p>
      </div>
      <span className="shrink-0 text-xs">{right}</span>
    </li>
  );

  let list: React.ReactNode[] = [];
  if (tab === "left") {
    list = queue.map((it, i) =>
      row(it.card.id, it.word.analysis.headword || it.word.phrase, it.word.analysis.meaning_vi, it.card.kind, (
        <span className={i === 0 ? "font-semibold text-indigo-600" : "text-slate-400"}>{i === 0 ? "đang ôn" : `#${i + 1}`}</span>
      )),
    );
  } else if (tab === "waiting") {
    list = [...waiting]
      .sort((a, b) => a.card.due.localeCompare(b.card.due))
      .map((it) =>
        row(it.card.id, it.word.analysis.headword || it.word.phrase, it.word.analysis.meaning_vi, it.card.kind, (
          <span className="text-slate-500">{when(it.card.due)}</span>
        )),
      );
  } else if (done) {
    list = done.map((d) => {
      const r = RATINGS[d.lastRating - 1];
      return row(d.cardId, d.headword, d.meaning_vi, d.kind, (
        <span className="flex items-center gap-2">
          <span className="tabular-nums text-slate-400">
            {time(d.lastAt)}
            {d.times > 1 && ` · ${d.times} lần`}
          </span>
          <span className={`rounded-full px-2 py-0.5 font-medium ring-1 ${r.cls}`}>{r.label}</span>
        </span>
      ));
    });
  }

  return (
    <section className="mt-2 space-y-2 rounded-2xl bg-white p-2 ring-1 ring-slate-200/70">
      <div className="flex gap-1 rounded-xl bg-slate-100 p-1 text-sm" role="tablist">
        {tabs.map((t) => (
          <button
            key={t.id}
            role="tab"
            aria-selected={tab === t.id}
            onClick={() => setTab(t.id)}
            className={`flex-1 whitespace-nowrap rounded-lg px-2 py-1 font-medium ${tab === t.id ? "bg-white text-slate-900 shadow-sm" : "text-slate-500"}`}
          >
            {"short" in t ? (
              <>
                <span className="sm:hidden">{t.short}</span>
                <span className="hidden sm:inline">{t.label}</span>
              </>
            ) : (
              t.label
            )}
            {t.n !== null && <span className="ml-1 tabular-nums text-slate-400">{t.n}</span>}
          </button>
        ))}
      </div>
      {error && tab === "done" && <p className="px-2 text-sm text-red-600">{error}</p>}
      {tab === "done" && !done && !error ? (
        <p className="px-2 py-3 text-sm text-slate-400">Đang tải…</p>
      ) : list.length === 0 ? (
        <p className="px-2 py-3 text-center text-sm text-slate-400">
          {tab === "left" ? "Hết thẻ cần ôn." : tab === "waiting" ? "Không có thẻ nào chờ quay lại." : "Hôm nay chưa ôn thẻ nào."}
        </p>
      ) : (
        <ul className="max-h-72 divide-y divide-slate-100 overflow-y-auto">{list}</ul>
      )}
    </section>
  );
}
