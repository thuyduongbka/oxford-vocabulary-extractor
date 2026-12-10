"use client";

import { useParams, useRouter } from "next/navigation";
import { useEffect, useState } from "react";
import { AnalysisView } from "@/components/AnalysisView";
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

export default function WordDetailPage() {
  const { id } = useParams<{ id: string }>();
  const router = useRouter();
  const [data, setData] = useState<{ word: Word; cards: CardRow[] } | null>(null);
  const [error, setError] = useState("");
  const [confirm, setConfirm] = useState(false);

  useEffect(() => {
    api<{ word: Word; cards: CardRow[] }>(`/api/words/${id}`)
      .then(setData)
      .catch((e) => setError(e.message));
  }, [id]);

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

  const { word, cards } = data;
  return (
    <div className="space-y-4">
      <button onClick={() => router.back()} className="text-sm font-medium text-indigo-600">
        ← Quay lại
      </button>
      {word.phrase.toLowerCase() !== word.analysis.headword.toLowerCase() && (
        <p className="text-sm text-slate-500">Bạn đã nhập: “{word.phrase}”</p>
      )}
      <article className="card">
        <AnalysisView a={word.analysis} context={word.context} sourceUrl={word.source_url} />
      </article>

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
    </div>
  );
}
