"use client";

import Link from "next/link";
import { useSearchParams } from "next/navigation";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { AnalysisView } from "@/components/AnalysisView";
import { SpeakButton } from "@/components/SpeakButton";
import { api, speak, youtubeLabel } from "@/lib/client";
import { KIND_LABEL } from "@/lib/kinds";
import type { CardRow, Grade, Word } from "@/lib/types";
import { typeLabel } from "@/lib/wordType";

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

/**
 * The sentence a dictation or word-order card uses this time: the one from the video, then the
 * AI's examples. It moves to the next one on every review, so the card is not learned by heart.
 * Word order skips sentences over 16 words while shorter ones exist.
 */
function pickSentence(word: Word, card: CardRow): { en: string; vi: string } {
  const a = word.analysis;
  let list = [...(word.context?.trim() ? [{ en: word.context.trim(), vi: "" }] : []), ...a.examples.filter((e) => e.en.trim())];
  if (card.kind === "order") {
    const short = list.filter((e) => e.en.split(/\s+/).length <= 16);
    if (short.length) list = short;
  }
  if (list.length === 0) return { en: a.cloze.sentence.replace(/_{2,}/, a.cloze.answer), vi: a.cloze.hint_vi };
  // dictation and order start at different examples, so one word's two cards differ
  return list[(card.fsrs.reps + (card.kind === "order" ? 1 : 0)) % list.length];
}

/**
 * The headword as it is said: without the placeholders a dictionary form carries
 * ("manage to do sth" -> "manage to", "give sb a hand" -> "give a hand").
 */
function bareHeadword(headword: string) {
  const bare = headword
    .replace(/\b(do sth|doing sth|sb|sth|somebody|someone|something)\b(?!['’])/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
  return bare || headword;
}

/** Words in a random order that is not the original one (seeded, so a re-render keeps it). */
function shuffled(words: string[], seedText: string): number[] {
  let seed = [...seedText].reduce((h, c) => (h * 31 + c.charCodeAt(0)) >>> 0, 7);
  const rnd = () => (seed = (seed * 1103515245 + 12345) >>> 0) / 2 ** 32;
  const idx = words.map((_, i) => i);
  for (let tries = 0; tries < 5; tries++) {
    for (let i = idx.length - 1; i > 0; i--) {
      const j = Math.floor(rnd() * (i + 1));
      [idx[i], idx[j]] = [idx[j], idx[i]];
    }
    if (idx.some((v, i) => words[v] !== words[i])) break;
  }
  return idx;
}

/**
 * Word-by-word comparison of an answer with the expected sentence: each expected word is marked
 * found or missing (longest common subsequence, ignoring case and punctuation).
 */
function diffWords(expected: string, given: string): { word: string; ok: boolean }[] {
  const e = expected.split(/\s+/).filter(Boolean);
  const g = norm(given).split(" ").filter(Boolean);
  const ek = e.map((w) => norm(w));
  const L = Array.from({ length: e.length + 1 }, () => new Array<number>(g.length + 1).fill(0));
  for (let i = e.length - 1; i >= 0; i--)
    for (let j = g.length - 1; j >= 0; j--)
      L[i][j] = ek[i] === g[j] ? L[i + 1][j + 1] + 1 : Math.max(L[i + 1][j], L[i][j + 1]);
  const out: { word: string; ok: boolean }[] = [];
  let i = 0;
  let j = 0;
  while (i < e.length) {
    if (j < g.length && ek[i] === g[j]) {
      out.push({ word: e[i], ok: true });
      i++;
      j++;
    } else if (j < g.length && L[i][j + 1] >= L[i + 1][j]) j++;
    else out.push({ word: e[i++], ok: ek[i - 1] === "" });
  }
  return out;
}

/**
 * The answer with its letters hidden, one blank per word: level 1 hides every letter
 * ("give up" -> "____ __"), level 2 shows each word's first letter ("g___ u_"). Punctuation stays.
 */
function hintMask(answer: string, level: number) {
  return answer
    .split(/\s+/)
    .filter(Boolean)
    .map((w) => {
      let first = level >= 2;
      return w.replace(/[\p{L}\p{N}]/gu, (ch) => {
        if (!first) return "_";
        first = false;
        return ch;
      });
    })
    .join("   ");
}

/** A typed phrase compared with placeholders written either way: somebody/someone = sb, something = sth. */
function phraseKey(s: string) {
  return norm(s)
    .replace(/\b(somebody|someone)\b/g, "sb")
    .replace(/\bsomething\b/g, "sth");
}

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
  /** 0 no hint yet, 1 blanks for each word, 2 their first letters */
  const [hint, setHint] = useState(0);

  const typing = card.kind !== "recognition";
  // dictation and order: an example sentence; order: its words, shuffled, and the ones picked so far
  const sentence = useMemo(() => pickSentence(word, card), [word, card]);
  const tokens = useMemo(() => sentence.en.split(/\s+/).filter(Boolean), [sentence]);
  const order = useMemo(() => shuffled(tokens, card.id + card.fsrs.reps), [tokens, card.id, card.fsrs.reps]);
  const [picked, setPicked] = useState<number[]>([]);
  // listening cards: dictation plays a whole sentence, listen only the word (shown with its IPA)
  const listening = card.kind === "dictation" || card.kind === "listen";
  const wordOnly = card.kind === "listen";
  const isOrder = card.kind === "order";
  // recall: the Vietnamese meaning is shown, the English word or phrase is typed
  const isRecall = card.kind === "recall";
  const heard = wordOnly ? { en: bareHeadword(a.headword), vi: "" } : sentence;
  const fullAnswer =
    card.kind === "cloze" ? a.cloze.sentence.replace(/_{2,}/, a.cloze.answer) : isRecall ? a.headword : heard.en;
  const expected = card.kind === "cloze" ? a.cloze.answer : fullAnswer;
  // what the learner answered: typed text, or the picked words in order
  const given = isOrder ? picked.map((i) => tokens[i]).join(" ") : typed;
  // a recalled phrase is right with or without its placeholders ("manage to do sth" or "manage to"),
  // and with them written either way ("somebody's" or "sb's")
  const exactMatch =
    typing &&
    given.trim() !== "" &&
    (norm(given) === norm(expected) ||
      (isRecall && [expected, bareHeadword(expected)].some((x) => phraseKey(given) === phraseKey(x))));
  // AI grading is for the cloze answer; the other typed cards have one exact answer, shown word by word
  const canAskAI = card.kind === "cloze";
  const showDiff = (listening || isOrder || isRecall) && given.trim() !== "" && !exactMatch;
  // hints are for the cards with a typed answer
  const canHint = typing && !isOrder;
  const nextHint = useCallback(() => {
    if (canHint && !revealed) setHint((h) => Math.min(2, h + 1));
  }, [canHint, revealed]);
  // The rating Enter picks on a typed card: Nhớ when right (Khó when a hint helped), Khó when the AI says
  // almost, Quên otherwise.
  const defaultRating = !typing
    ? null
    : (exactMatch || grade?.verdict === "correct") && !hint
      ? 3
      : exactMatch || grade?.verdict === "correct" || grade?.verdict === "almost"
        ? 2
        : 1;
  const defaultNote = !typing
    ? ""
    : exactMatch
      ? hint
        ? "Đúng nhờ gợi ý"
        : "Gõ đúng"
      : grade?.verdict === "correct"
        ? "AI chấm đúng"
        : grade?.verdict === "almost"
          ? "AI chấm gần đúng"
          : given.trim()
            ? isOrder
              ? "Xếp sai"
              : "Gõ sai"
            : isOrder
              ? "Chưa xếp"
              : "Chưa gõ";

  useEffect(() => {
    if (card.kind === "recognition") speak(a.headword);
    if (listening) speak(heard.en, wordOnly ? 0.8 : 0.9);
  }, [card.kind, a.headword, heard.en, listening, wordOnly]);

  // What Ctrl+Space plays: the word or dictation audio, or the answer once shown (never the answer before)
  const replayText =
    card.kind === "recognition" ? a.headword : listening ? heard.en : revealed ? fullAnswer : "";
  const lastReplay = useRef(0);
  const replay = useCallback(() => {
    if (!replayText) return;
    // a second press soon after plays it slowly
    const slow = Date.now() - lastReplay.current < 4000;
    lastReplay.current = slow ? 0 : Date.now();
    speak(replayText, slow ? 0.55 : wordOnly ? 0.8 : 0.9);
  }, [replayText, wordOnly]);

  // Keyboard shortcuts on desktop: Space/Enter to reveal, 1-4 to rate, Enter for "Quên" when a typed answer is wrong,
  // Ctrl+Space to hear it again, Ctrl+G for a hint (both also while typing).
  useEffect(() => {
    function onKey(e: KeyboardEvent) {
      if (e.ctrlKey && e.code === "Space") {
        e.preventDefault();
        replay();
        return;
      }
      if (e.ctrlKey && e.code === "KeyG") {
        // the browser's "find next" otherwise
        e.preventDefault();
        nextHint();
        return;
      }
      if ((e.target as HTMLElement)?.tagName === "TEXTAREA" || (e.target as HTMLElement)?.tagName === "INPUT") return;
      if (!revealed && isOrder && e.key === "Backspace") {
        // word order: take back the last word picked
        e.preventDefault();
        setPicked((p) => p.slice(0, -1));
      } else if (!revealed && (e.key === " " || e.key === "Enter")) {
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
  }, [revealed, defaultRating, onAnswer, replay, nextHint, isOrder]);

  function reveal() {
    setRevealed(true);
    if (card.kind !== "recognition" && !listening) speak(fullAnswer);
  }

  async function askAI() {
    setGrading(true);
    setGradeError("");
    try {
      const task = `Fill in the blank: ${a.cloze.sentence}`;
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

        {isRecall && (
          <div className="space-y-2 py-4 text-center">
            <p className="text-sm text-slate-500">Gõ từ tiếng Anh có nghĩa:</p>
            <p className="text-2xl font-semibold leading-snug text-slate-900">{a.meaning_vi}</p>
            {a.type && <p className="text-sm text-slate-400">{typeLabel(a.type)}</p>}
            {revealed && (
              <p className="flex items-center justify-center gap-1">
                {a.ipa && <span className="font-mono text-slate-500">{a.ipa}</span>}
                <SpeakButton text={a.headword} />
              </p>
            )}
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

        {listening && (
          <div className="space-y-3 py-2 text-center">
            {wordOnly ? (
              <>
                <p className="text-sm text-slate-500">Nghe, nhìn phiên âm rồi gõ lại từ:</p>
                {a.ipa && <p className="font-mono text-2xl text-slate-800">{a.ipa}</p>}
              </>
            ) : (
              <p className="text-sm text-slate-500">Nghe rồi gõ lại cả câu (có cụm “{a.headword}”):</p>
            )}
            <div className="flex justify-center gap-2">
              <button className="btn-primary px-5" onClick={() => speak(heard.en, wordOnly ? 0.8 : 0.9)}>
                🔊 Nghe
              </button>
              <button className="btn-ghost px-5" onClick={() => speak(heard.en, 0.55)}>
                🐢 Nghe chậm
              </button>
            </div>
            <p className="hidden text-xs text-slate-400 sm:block">
              <kbd className="rounded bg-slate-100 px-1 font-mono">Ctrl</kbd> + <kbd className="rounded bg-slate-100 px-1 font-mono">Space</kbd>{" "}
              để nghe lại, bấm thêm lần nữa để nghe chậm
            </p>
            {revealed && heard.vi && <p className="text-slate-500">🇻🇳 {heard.vi}</p>}
          </div>
        )}

        {isOrder && (
          <div className="space-y-3 py-2">
            <p className="text-sm text-slate-500">
              Bấm các từ theo đúng thứ tự để thành câu:
              <span className="hidden text-xs text-slate-400 sm:inline"> (<kbd className="rounded bg-slate-100 px-1 font-mono">Backspace</kbd> gỡ từ vừa chọn)</span>
            </p>
            {sentence.vi && <p className="text-slate-600">🇻🇳 {sentence.vi}</p>}
            <div className="flex min-h-12 flex-wrap gap-1.5 rounded-xl border-2 border-dashed border-slate-200 p-2">
              {picked.length === 0 && <span className="self-center px-1 text-sm text-slate-400">Câu của bạn hiện ở đây</span>}
              {picked.map((i, k) => (
                <button
                  key={`p-${i}`}
                  disabled={revealed}
                  onClick={() => setPicked((p) => p.filter((_, x) => x !== k))}
                  className="rounded-lg bg-indigo-600 px-2.5 py-1 font-medium text-white disabled:opacity-90"
                >
                  {tokens[i]}
                </button>
              ))}
            </div>
            {!revealed && (
              <div className="flex flex-wrap gap-1.5">
                {order
                  .filter((i) => !picked.includes(i))
                  .map((i) => (
                    <button
                      key={`t-${i}`}
                      onClick={() => setPicked((p) => [...p, i])}
                      className="rounded-lg bg-white px-2.5 py-1 font-medium text-slate-800 ring-1 ring-slate-300 hover:bg-slate-50"
                    >
                      {tokens[i]}
                    </button>
                  ))}
              </div>
            )}
          </div>
        )}

        {typing && card.kind !== "order" && (
          <textarea
            className="input resize-none"
            rows={card.kind === "dictation" ? 2 : 1}
            placeholder={
              card.kind === "cloze"
                ? "Gõ phần còn thiếu…"
                : isRecall
                  ? "Gõ từ tiếng Anh…"
                  : wordOnly
                    ? "Gõ từ bạn nghe được…"
                    : "Gõ lại câu bạn nghe được…"
            }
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
        {canHint && hint > 0 && !revealed && (
          <p className="whitespace-pre-wrap break-words rounded-xl bg-amber-50 px-3 py-2 text-center font-mono text-lg tracking-widest text-amber-900">
            {hintMask(expected, hint)}
          </p>
        )}

        {/* ---------- Back ---------- */}
        {revealed && (
          <div className="space-y-4 border-t border-slate-100 pt-4">
            {typing && (
              <div className="space-y-2">
                {given.trim() && (
                  <p className={exactMatch ? "font-semibold text-emerald-700" : "text-slate-600"}>
                    {exactMatch ? "✓ Chính xác!" : <>Bạn {isOrder ? "xếp" : "viết"}: <span className="font-medium text-slate-900">{given}</span></>}
                  </p>
                )}
                <div className="flex items-start gap-1 rounded-xl bg-emerald-50 px-3 py-2">
                  <p className="flex-1 font-medium text-emerald-900">
                    {showDiff
                      ? // words the answer missed or got wrong are marked
                        diffWords(fullAnswer, given).map((d, k) => (
                          <span key={k}>
                            {k > 0 && " "}
                            <span className={d.ok ? "" : "rounded bg-amber-200 px-0.5 text-amber-950"}>{d.word}</span>
                          </span>
                        ))
                      : fullAnswer}
                  </p>
                  <SpeakButton text={fullAnswer} />
                </div>
                {showDiff && (
                  <p className="text-xs text-slate-500">Chữ tô vàng là chỗ bạn {isOrder ? "xếp sai" : listening ? "nghe sót hoặc gõ sai" : "gõ sai"}.</p>
                )}
                {canAskAI && given.trim() && !exactMatch && !grade && (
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
          <div className="flex gap-2">
            {canHint && (
              <button
                className="btn-ghost shrink-0 bg-white px-4 shadow-lg disabled:opacity-60"
                onClick={nextHint}
                disabled={hint >= 2}
                title="Ctrl + G"
              >
                💡 {hint === 0 ? "Gợi ý" : hint === 1 ? "Chữ đầu" : "Hết gợi ý"}
                <span className="ml-1 hidden text-xs font-normal text-slate-400 sm:inline">Ctrl+G</span>
              </button>
            )}
            <button className="btn-primary min-w-0 flex-1 py-3.5 text-lg shadow-lg" onClick={reveal}>
              Xem đáp án
            </button>
          </div>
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
