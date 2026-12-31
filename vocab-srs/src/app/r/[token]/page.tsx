"use client";

import Link from "next/link";
import { useParams } from "next/navigation";
import { useEffect, useState } from "react";
import { RangeSwitch, ReportView } from "@/components/ReportView";
import { api } from "@/lib/client";
import type { Report } from "@/lib/report";

/** A study report opened from a shared link: read-only, no login. */
export default function SharedReportPage() {
  const { token } = useParams<{ token: string }>();
  const [days, setDays] = useState(30);
  const [report, setReport] = useState<Report | null>(null);
  const [error, setError] = useState("");

  useEffect(() => {
    let live = true;
    api<Report>(`/api/shared-report/${encodeURIComponent(token)}?days=${days}`)
      .then((r) => live && setReport(r))
      .catch((e) => live && setError(e.message));
    return () => {
      live = false;
    };
  }, [token, days]);

  const r = report?.days === days ? report : null;

  return (
    <>
      <header className="border-b border-slate-200 bg-white pt-[env(safe-area-inset-top)]">
        <div className="mx-auto flex h-14 max-w-2xl items-center justify-between px-4">
          <Link href="/" className="flex items-center gap-2 font-bold text-slate-900">
            <span className="flex h-8 w-8 items-center justify-center rounded-lg bg-indigo-600 text-sm text-white">Aa</span>
            Sổ từ vựng
          </Link>
          <span className="text-sm text-slate-500">Báo cáo được chia sẻ</span>
        </div>
      </header>
      <main className="mx-auto w-full max-w-2xl space-y-5 px-4 pb-12 pt-5">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <h1 className="text-xl font-bold">Báo cáo học tập{r?.learner.name ? ` của ${r.learner.name}` : ""}</h1>
          {!error && <RangeSwitch days={days} onChange={setDays} />}
        </div>
        {error && <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>}
        {!r && !error && <p className="text-slate-500">Đang tải…</p>}
        {r && <ReportView r={r} linkWords={false} />}
      </main>
    </>
  );
}
