"use client";

import Link from "next/link";
import { useEffect, useState } from "react";
import { api } from "@/lib/client";
import type { Mastery, Report } from "@/lib/report";
import type { CardKind } from "@/lib/types";

const RANGES = [
  { days: 7, label: "7 ngày" },
  { days: 30, label: "30 ngày" },
  { days: 90, label: "90 ngày" },
];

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

export default function ReportPage() {
  const [days, setDays] = useState(30);
  const [report, setReport] = useState<Report | null>(null);
  const [error, setError] = useState("");

  useEffect(() => {
    let live = true;
    api<Report>(`/api/report?days=${days}`)
      .then((r) => live && setReport(r))
      .catch((e) => live && setError(e.message));
    return () => {
      live = false;
    };
  }, [days]);

  const r = report?.days === days ? report : null;

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <h1 className="text-xl font-bold">Báo cáo học tập</h1>
        <div className="flex rounded-full bg-slate-100 p-1" role="group" aria-label="Khoảng thời gian">
          {RANGES.map((x) => (
            <button
              key={x.days}
              onClick={() => setDays(x.days)}
              aria-pressed={days === x.days}
              className={`rounded-full px-3 py-1 text-sm font-medium ${
                days === x.days ? "bg-white text-slate-900 shadow-sm" : "text-slate-500"
              }`}
            >
              {x.label}
            </button>
          ))}
        </div>
      </div>

      {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}
      {!r && !error && <p className="text-slate-500">Đang tải…</p>}

      {r && (
        <>
          <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
            <Tile
              label="Chuỗi ngày học"
              value={`${r.streak.current} ngày`}
              sub={
                r.streak.current > 0 && !r.streak.studiedToday
                  ? "Ôn hôm nay để giữ chuỗi!"
                  : `Kỷ lục ${r.streak.best} ngày`
              }
            />
            <Tile label="Lượt ôn" value={r.totals.reviews} sub={`${r.totals.studyDays}/${r.days} ngày có học`} />
            <Tile
              label="Tỉ lệ nhớ"
              value={r.totals.accuracy === null ? "–" : `${r.totals.accuracy}%`}
              sub="số lượt không bấm “Quên”"
            />
            <Tile label="Từ mới thêm" value={r.totals.wordsAdded} sub={`bắt đầu học ${r.totals.cardsStarted} thẻ`} />
          </div>

          <DailyChart daily={r.daily} />

          <section className="card space-y-3">
            <h2 className="font-semibold">Mức độ thuộc từ ({total(r.mastery)} từ)</h2>
            <MasteryBar mastery={r.mastery} />
          </section>

          <section className="card space-y-3">
            <h2 className="font-semibold">Tỉ lệ nhớ theo dạng bài ({RANGES.find((x) => x.days === r.days)!.label})</h2>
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
                {r.hardest.map((w) => (
                  <li key={w.id}>
                    <Link href={`/words/${w.id}`} className="flex items-center gap-3 px-4 py-3 hover:bg-slate-50">
                      <div className="min-w-0 flex-1">
                        <p className="font-medium">{w.phrase}</p>
                        <p className="truncate text-sm text-slate-500">{w.meaning_vi}</p>
                      </div>
                      <span className="shrink-0 text-sm tabular-nums text-slate-500">quên {w.lapses} lần</span>
                    </Link>
                  </li>
                ))}
              </ul>
            </section>
          )}
        </>
      )}
    </div>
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
