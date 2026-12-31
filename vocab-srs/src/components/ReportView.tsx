"use client";

import Link from "next/link";
import { useState } from "react";
import { api } from "@/lib/client";
import type { Mastery, Report } from "@/lib/report";
import type { CardKind } from "@/lib/types";

export const RANGES = [
  { days: 7, label: "7 ngày" },
  { days: 30, label: "30 ngày" },
  { days: 90, label: "90 ngày" },
];

/** The 7 / 30 / 90 days switch above a report. */
export function RangeSwitch({ days, onChange }: { days: number; onChange: (d: number) => void }) {
  return (
    <div className="flex rounded-full bg-slate-100 p-1" role="group" aria-label="Khoảng thời gian">
      {RANGES.map((x) => (
        <button
          key={x.days}
          onClick={() => onChange(x.days)}
          aria-pressed={days === x.days}
          className={`rounded-full px-3 py-1 text-sm font-medium ${
            days === x.days ? "bg-white text-slate-900 shadow-sm" : "text-slate-500"
          }`}
        >
          {x.label}
        </button>
      ))}
    </div>
  );
}

// remembered / forgot: two categorical colours, checked for colour-blind separation
const C_OK = "#4f46e5";
const C_FORGOT = "#f59e0b";

// one hue, light → dark, for an ordered scale
const MASTERY: { id: Mastery; label: string; color: string; hint: string }[] = [
  { id: "new", label: "Chưa học", color: "#e0e7ff", hint: "chưa ôn thẻ nào" },
  { id: "learning", label: "Đang học", color: "#a5b4fc", hint: "còn thẻ mới hoặc vừa quên" },
  { id: "known", label: "Đã nhớ", color: "#6366f1", hint: "mọi thẻ đã vào lịch ôn" },
  { id: "mature", label: "Thuộc lâu", color: "#3730a3", hint: "nhớ được từ 3 tuần trở lên" },
];

const KINDS: { id: CardKind; label: string }[] = [
  { id: "recognition", label: "Nhận biết nghĩa" },
  { id: "cloze", label: "Điền vào chỗ trống" },
  { id: "production", label: "Tự viết câu" },
];

const WEEKDAY = ["CN", "T2", "T3", "T4", "T5", "T6", "T7"];
function dayLabel(date: string, long = false) {
  const [y, m, d] = date.split("-").map(Number);
  const wd = WEEKDAY[new Date(Date.UTC(y, m - 1, d)).getUTCDay()];
  return long ? `${wd}, ${d}/${m}` : `${d}/${m}`;
}

/**
 * A study report: the owner's own page and the shared read-only link both show this.
 * linkWords: the hardest words link to the notebook (only the owner can open them).
 */
export function ReportView({
  r,
  linkWords,
  onLearnerSaved,
}: {
  r: Report;
  linkWords: boolean;
  /** the owner's page: the name and intro can be edited; saves them and passes the new values */
  onLearnerSaved?: (learner: Report["learner"]) => void;
}) {
  return (
    <>
      <LearnerCard learner={r.learner} onSaved={onLearnerSaved} />
      <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
        <Tile
          label="Chuỗi ngày học"
          value={`${r.streak.current} ngày`}
          sub={r.streak.current > 0 && !r.streak.studiedToday ? "Ôn hôm nay để giữ chuỗi!" : `Kỷ lục ${r.streak.best} ngày`}
        />
        <Tile label="Lượt ôn" value={r.totals.reviews} sub={`${r.totals.studyDays}/${r.days} ngày có học`} />
        <Tile
          label="Tỉ lệ nhớ"
          value={r.totals.accuracy === null ? "–" : `${r.totals.accuracy}%`}
          sub="số lượt không bấm “Quên”"
        />
        <Tile label="Từ mới thêm" value={r.totals.wordsAdded} sub={`bắt đầu học ${r.totals.cardsStarted} thẻ`} />
      </div>

      <StudyCalendar daily={r.daily} studyDays={r.totals.studyDays} />

      <DailyChart daily={r.daily} />

      <section className="card space-y-3">
        <h2 className="font-semibold">Mức độ thuộc từ ({total(r.mastery)} từ)</h2>
        <MasteryBar mastery={r.mastery} />
      </section>

      <section className="card space-y-3">
        <h2 className="font-semibold">Tỉ lệ nhớ theo dạng bài ({r.days} ngày)</h2>
        <ul className="space-y-3">
          {KINDS.map((k) => {
            const s = r.byKind[k.id];
            return (
              <li key={k.id} className="space-y-1">
                <div className="flex justify-between text-sm">
                  <span className="text-slate-700">{k.label}</span>
                  <span className="tabular-nums text-slate-500">
                    {s.accuracy === null ? "chưa ôn" : `${s.accuracy}% · ${s.reviews} lượt`}
                  </span>
                </div>
                <div className="h-2 overflow-hidden rounded-full bg-slate-100">
                  <div className="h-full rounded-full" style={{ width: `${s.accuracy ?? 0}%`, background: C_OK }} />
                </div>
              </li>
            );
          })}
        </ul>
      </section>

      <Forecast forecast={r.forecast} />

      {r.hardest.length > 0 && (
        <section className="space-y-2">
          <h2 className="font-semibold">Từ hay quên nhất</h2>
          <ul className="divide-y divide-slate-100 overflow-hidden rounded-2xl bg-white ring-1 ring-slate-200/70">
            {r.hardest.map((w) => {
              const body = (
                <>
                  <div className="min-w-0 flex-1">
                    <p className="font-medium">{w.phrase}</p>
                    <p className="truncate text-sm text-slate-500">{w.meaning_vi}</p>
                  </div>
                  <span className="shrink-0 text-sm tabular-nums text-slate-500">quên {w.lapses} lần</span>
                </>
              );
              return (
                <li key={w.id}>
                  {linkWords ? (
                    <Link href={`/words/${w.id}`} className="flex items-center gap-3 px-4 py-3 hover:bg-slate-50">
                      {body}
                    </Link>
                  ) : (
                    <div className="flex items-center gap-3 px-4 py-3">{body}</div>
                  )}
                </li>
              );
            })}
          </ul>
        </section>
      )}
    </>
  );
}

function sinceLabel(date: string) {
  const [y, m, d] = date.split("-").map(Number);
  return `${d}/${m}/${y}`;
}

/** Who the report is about. On the owner's page the name and intro can be edited. */
function LearnerCard({
  learner,
  onSaved,
}: {
  learner: Report["learner"];
  onSaved?: (learner: Report["learner"]) => void;
}) {
  const [editing, setEditing] = useState(false);
  const [name, setName] = useState(learner.name);
  const [bio, setBio] = useState(learner.bio);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");

  async function save() {
    setBusy(true);
    setError("");
    try {
      const r = await api<{ settings: { displayName?: string; bio?: string } }>("/api/settings", {
        body: { displayName: name, bio },
      });
      onSaved?.({ ...learner, name: r.settings.displayName ?? "", bio: r.settings.bio ?? "" });
      setEditing(false);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  if (editing) {
    return (
      <section className="card space-y-3">
        <label className="block space-y-1">
          <span className="text-sm font-medium text-slate-700">Tên hiển thị</span>
          <input className="input" maxLength={60} value={name} onChange={(e) => setName(e.target.value)} placeholder="Ví dụ: Minh Hoà" />
        </label>
        <label className="block space-y-1">
          <span className="text-sm font-medium text-slate-700">Giới thiệu ngắn</span>
          <input
            className="input"
            maxLength={160}
            value={bio}
            onChange={(e) => setBio(e.target.value)}
            placeholder="Ví dụ: Mục tiêu IELTS 6.5, học 20 phút mỗi tối"
          />
        </label>
        <p className="text-xs text-slate-500">Hiện ở đầu báo cáo và trên link chia sẻ. Email của bạn không bao giờ hiện.</p>
        {error && <p className="text-sm text-red-600">{error}</p>}
        <div className="flex gap-2">
          <button className="btn-primary text-sm" onClick={save} disabled={busy}>
            {busy ? "Đang lưu…" : "Lưu"}
          </button>
          <button
            className="btn-ghost text-sm"
            onClick={() => {
              setName(learner.name);
              setBio(learner.bio);
              setEditing(false);
            }}
          >
            Huỷ
          </button>
        </div>
      </section>
    );
  }

  const shownName = learner.name || (onSaved ? "Chưa đặt tên" : "Người học");
  const facts = [
    learner.since && `Bắt đầu học từ ${sinceLabel(learner.since)}`,
    `${learner.words} từ trong sổ`,
  ].filter(Boolean);

  return (
    <section className="card flex items-center gap-4">
      <span className="flex h-12 w-12 shrink-0 items-center justify-center rounded-full bg-indigo-100 text-lg font-bold text-indigo-700">
        {(learner.name || "?").trim().charAt(0).toUpperCase()}
      </span>
      <div className="min-w-0 flex-1">
        <p className={`font-semibold ${learner.name ? "text-slate-900" : "text-slate-400"}`}>{shownName}</p>
        {learner.bio && <p className="text-sm text-slate-600">{learner.bio}</p>}
        <p className="text-xs text-slate-500">{facts.join(" · ")}</p>
      </div>
      {onSaved && (
        <button className="btn-ghost shrink-0 px-3 py-1.5 text-sm" onClick={() => setEditing(true)}>
          Sửa
        </button>
      )}
    </section>
  );
}

// light -> dark steps of the indigo ramp for "how much was studied that day"; a no-study day stays gray
const HEAT = ["#f1f5f9", "#c7d2fe", "#818cf8", "#4f46e5", "#312e81"];
const HEAT_LABEL = ["Không học", "Ít", "Vừa", "Nhiều", "Rất nhiều"];

/** 0 for no study, else 1-4 by the share of the busiest day in the range. */
function heatLevel(reviews: number, max: number) {
  if (reviews <= 0) return 0;
  return Math.min(4, Math.ceil((reviews / max) * 4));
}

/** Calendar of study days: one cell per day, columns are weeks (Mon-Sun), darker = more reviews. */
function StudyCalendar({ daily, studyDays }: { daily: Report["daily"]; studyDays: number }) {
  const [hover, setHover] = useState<string | null>(null);
  const max = Math.max(1, ...daily.map((d) => d.reviews));
  // pad the first week so each row is one weekday (Monday on top)
  const [y, m, d] = daily[0].date.split("-").map(Number);
  const lead = (new Date(Date.UTC(y, m - 1, d)).getUTCDay() + 6) % 7;
  const cells: (Report["daily"][number] | null)[] = [...Array<null>(lead).fill(null), ...daily];
  const weeks: (typeof cells)[] = [];
  for (let i = 0; i < cells.length; i += 7) weeks.push(cells.slice(i, i + 7));
  const shown = daily.find((x) => x.date === hover);
  const counts = [0, 0, 0, 0, 0];
  daily.forEach((x) => counts[heatLevel(x.reviews, max)]++);

  return (
    <section className="card space-y-3">
      <div className="flex flex-wrap items-baseline justify-between gap-2">
        <h2 className="font-semibold">Ngày học ít, học nhiều</h2>
        <span className="text-sm text-slate-500">
          {studyDays}/{daily.length} ngày có học
        </span>
      </div>
      <p className="h-5 text-sm text-slate-600" aria-live="polite">
        {shown ? (
          <>
            <b className="text-slate-900">{dayLabel(shown.date, true)}</b>:{" "}
            {shown.reviews > 0 ? `${shown.reviews} lượt ôn (${HEAT_LABEL[heatLevel(shown.reviews, max)].toLowerCase()})` : "không học"}
          </>
        ) : (
          <span className="text-slate-400">Chạm hoặc rê chuột vào ô để xem ngày đó</span>
        )}
      </p>
      <div className="flex gap-2" onMouseLeave={() => setHover(null)}>
        <div className="grid shrink-0 grid-rows-7 gap-[3px] text-[10px] leading-none text-slate-400">
          {["T2", "", "T4", "", "T6", "", "CN"].map((l, i) => (
            <span key={i} className="flex h-3.5 items-center sm:h-4">
              {l}
            </span>
          ))}
        </div>
        <div className="flex gap-[3px] overflow-x-auto">
          {weeks.map((w, wi) => (
            <div key={wi} className="grid grid-rows-7 gap-[3px]">
              {w.map((c, di) =>
                c ? (
                  <button
                    key={c.date}
                    type="button"
                    aria-label={`${dayLabel(c.date, true)}: ${c.reviews} lượt ôn`}
                    onMouseEnter={() => setHover(c.date)}
                    onFocus={() => setHover(c.date)}
                    onClick={() => setHover(c.date)}
                    className={`h-3.5 w-3.5 rounded-[3px] sm:h-4 sm:w-4 ${
                      hover === c.date ? "ring-2 ring-slate-900 ring-offset-1" : ""
                    }`}
                    style={{ background: HEAT[heatLevel(c.reviews, max)] }}
                  />
                ) : (
                  <span key={`pad-${di}`} className="h-3.5 w-3.5 sm:h-4 sm:w-4" />
                ),
              )}
            </div>
          ))}
        </div>
      </div>
      <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs text-slate-600">
        {HEAT.map((c, i) => (
          <span key={c} className="flex items-center gap-1.5">
            <span className="h-3 w-3 rounded-[3px] ring-1 ring-slate-200" style={{ background: c }} />
            {HEAT_LABEL[i]} <span className="tabular-nums text-slate-400">({counts[i]})</span>
          </span>
        ))}
      </div>
      <p className="text-xs text-slate-500">
        Màu theo số lượt ôn so với ngày ôn nhiều nhất ({max} lượt). Số ngày trong ngoặc. Bảng từng ngày nằm ở biểu đồ bên dưới.
      </p>
    </section>
  );
}

function total(m: Record<Mastery, number>) {
  return Object.values(m).reduce((a, b) => a + b, 0);
}

function Tile({ label, value, sub }: { label: string; value: string | number; sub: string }) {
  return (
    <div className="card space-y-0.5 p-4">
      <p className="text-xs font-medium text-slate-500">{label}</p>
      <p className="text-2xl font-bold tabular-nums text-slate-900">{value}</p>
      <p className="text-xs text-slate-500">{sub}</p>
    </div>
  );
}

function Legend({ items }: { items: { label: string; color: string }[] }) {
  return (
    <div className="flex flex-wrap gap-x-4 gap-y-1 text-xs text-slate-600">
      {items.map((i) => (
        <span key={i.label} className="flex items-center gap-1.5">
          <span className="h-2.5 w-2.5 rounded-sm" style={{ background: i.color }} />
          {i.label}
        </span>
      ))}
    </div>
  );
}

function DailyChart({ daily }: { daily: Report["daily"] }) {
  const [hover, setHover] = useState<number | null>(null);
  const max = Math.max(1, ...daily.map((d) => d.reviews));
  const h = 140;
  const shown = hover === null ? null : daily[hover];
  // a few date labels under the axis, never one per bar
  const ticks = [0, Math.floor((daily.length - 1) / 2), daily.length - 1];

  return (
    <section className="card space-y-3">
      <div className="flex flex-wrap items-baseline justify-between gap-2">
        <h2 className="font-semibold">Lượt ôn mỗi ngày</h2>
        <Legend items={[{ label: "Nhớ", color: C_OK }, { label: "Quên", color: C_FORGOT }]} />
      </div>
      <p className="h-5 text-sm text-slate-600" aria-live="polite">
        {shown ? (
          <>
            <b className="text-slate-900">{dayLabel(shown.date, true)}</b>: {shown.reviews} lượt ôn
            {shown.reviews > 0 && <>, quên {shown.forgot}</>}
            {shown.added > 0 && <> · thêm {shown.added} từ</>}
          </>
        ) : (
          <span className="text-slate-400">Chạm hoặc rê chuột vào cột để xem chi tiết</span>
        )}
      </p>
      <div className="relative" style={{ height: h }} onMouseLeave={() => setHover(null)}>
        {/* recessive gridline at the top value */}
        <div className="absolute inset-x-0 top-0 border-t border-dashed border-slate-200" />
        <span className="absolute -top-2.5 right-0 bg-white pl-1 text-[10px] tabular-nums text-slate-400">{max}</span>
        <div className="absolute inset-0 flex items-end" style={{ gap: daily.length > 40 ? 1 : 3 }}>
          {daily.map((d, i) => {
            const okH = ((d.reviews - d.forgot) / max) * h;
            const forgotH = (d.forgot / max) * h;
            return (
              <button
                key={d.date}
                type="button"
                aria-label={`${dayLabel(d.date, true)}: ${d.reviews} lượt, quên ${d.forgot}`}
                onMouseEnter={() => setHover(i)}
                onFocus={() => setHover(i)}
                onClick={() => setHover(i)}
                className={`flex h-full min-w-0 flex-1 flex-col justify-end rounded-t ${hover === i ? "bg-slate-100" : ""}`}
              >
                {forgotH > 0 && (
                  <span
                    className="block w-full rounded-t"
                    style={{ height: forgotH, background: C_FORGOT, marginBottom: okH > 0 ? 2 : 0 }}
                  />
                )}
                {okH > 0 && (
                  <span className={`block w-full ${forgotH > 0 ? "" : "rounded-t"}`} style={{ height: okH, background: C_OK }} />
                )}
              </button>
            );
          })}
        </div>
      </div>
      <div className="flex justify-between border-t border-slate-200 pt-1 text-[11px] tabular-nums text-slate-400">
        {ticks.map((t, k) => (
          <span key={k}>{k === ticks.length - 1 ? "Hôm nay" : dayLabel(daily[t].date)}</span>
        ))}
      </div>
      <details className="text-sm">
        <summary className="cursor-pointer text-slate-500">Xem dạng bảng</summary>
        <div className="mt-2 max-h-64 overflow-auto">
          <table className="w-full text-left tabular-nums">
            <thead className="text-slate-500">
              <tr>
                <th className="py-1 font-medium">Ngày</th>
                <th className="py-1 font-medium">Lượt ôn</th>
                <th className="py-1 font-medium">Quên</th>
                <th className="py-1 font-medium">Từ thêm</th>
              </tr>
            </thead>
            <tbody>
              {[...daily].reverse().map((d) => (
                <tr key={d.date} className="border-t border-slate-100">
                  <td className="py-1">{dayLabel(d.date, true)}</td>
                  <td className="py-1">{d.reviews}</td>
                  <td className="py-1">{d.forgot}</td>
                  <td className="py-1">{d.added}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </details>
    </section>
  );
}

function MasteryBar({ mastery }: { mastery: Record<Mastery, number> }) {
  const sum = total(mastery);
  if (sum === 0) return <p className="text-sm text-slate-500">Chưa có từ nào.</p>;
  return (
    <>
      <div className="flex h-4 gap-0.5 overflow-hidden rounded-full">
        {MASTERY.filter((m) => mastery[m.id] > 0).map((m) => (
          <div
            key={m.id}
            title={`${m.label}: ${mastery[m.id]} từ`}
            style={{ width: `${(mastery[m.id] / sum) * 100}%`, background: m.color }}
          />
        ))}
      </div>
      <ul className="grid grid-cols-2 gap-2 sm:grid-cols-4">
        {MASTERY.map((m) => (
          <li key={m.id} className="flex gap-2">
            <span className="mt-1 h-2.5 w-2.5 shrink-0 rounded-sm ring-1 ring-slate-200" style={{ background: m.color }} />
            <div>
              <p className="text-sm text-slate-700">
                {m.label} <b className="tabular-nums text-slate-900">{mastery[m.id]}</b>
              </p>
              <p className="text-xs text-slate-500">{m.hint}</p>
            </div>
          </li>
        ))}
      </ul>
    </>
  );
}

function Forecast({ forecast }: { forecast: Report["forecast"] }) {
  const max = Math.max(1, ...forecast.map((f) => f.cards));
  return (
    <section className="card space-y-3">
      <h2 className="font-semibold">Lịch ôn 7 ngày tới</h2>
      <div className="grid grid-cols-7 items-end gap-2">
        {forecast.map((f, i) => (
          <div key={f.date} className="flex flex-col items-center gap-1">
            <span className="text-xs tabular-nums text-slate-700">{f.cards}</span>
            <div className="flex h-20 w-full items-end">
              <div
                className="w-full rounded-t"
                style={{ height: `${(f.cards / max) * 100}%`, minHeight: f.cards ? 2 : 0, background: C_OK }}
              />
            </div>
            <span className="text-[11px] text-slate-500">{i === 0 ? "Nay" : dayLabel(f.date, true).split(",")[0]}</span>
          </div>
        ))}
      </div>
      <p className="text-xs text-slate-500">Chỉ tính thẻ đã học; thẻ mới được thêm theo giới hạn mỗi ngày.</p>
    </section>
  );
}
