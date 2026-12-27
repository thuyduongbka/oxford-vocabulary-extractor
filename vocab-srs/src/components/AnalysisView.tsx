"use client";

import type { Analysis } from "@/lib/types";
import { youtubeLabel } from "@/lib/client";
import { typeLabel } from "@/lib/wordType";
import { SpeakButton } from "./SpeakButton";

function Section({ title, children }: { title: string; children: React.ReactNode }) {
  return (
    <section className="space-y-1.5">
      <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-500">{title}</h3>
      {children}
    </section>
  );
}

function Chips({ items }: { items: string[] }) {
  return (
    <div className="flex flex-wrap gap-1.5">
      {items.map((s) => (
        <span key={s} className="rounded-full bg-slate-100 px-2.5 py-1 text-sm text-slate-700">
          {s}
        </span>
      ))}
    </div>
  );
}

export function AnalysisView({
  a,
  context,
  sourceUrl,
  compact = false,
}: {
  a: Analysis;
  context?: string | null;
  sourceUrl?: string | null;
  compact?: boolean;
}) {
  const yt = youtubeLabel(sourceUrl ?? null);
  return (
    <div className="space-y-5">
      {!compact && (
        <header className="space-y-1">
          <div className="flex items-center gap-1">
            <h2 className="text-2xl font-bold text-slate-900">{a.headword}</h2>
            <SpeakButton text={a.headword} />
          </div>
          <div className="flex flex-wrap items-center gap-2 text-sm text-slate-500">
            {a.ipa && <span className="font-mono">{a.ipa}</span>}
            {a.type && (
              <span className="rounded bg-indigo-50 px-1.5 py-0.5 text-indigo-700" title={a.type}>
                {typeLabel(a.type)}
              </span>
            )}
            {a.cefr && <span className="rounded bg-amber-50 px-1.5 py-0.5 font-medium text-amber-700">{a.cefr}</span>}
            {a.register && <span className="rounded bg-slate-100 px-1.5 py-0.5">{a.register}</span>}
          </div>
        </header>
      )}

      <Section title="Nghĩa">
        <p className="text-lg font-medium text-slate-900">{a.meaning_vi}</p>
        <p className="text-slate-600">{a.meaning_en}</p>
      </Section>

      {(context || a.context_meaning_vi) && (
        <Section title="Trong video">
          {context && (
            <blockquote className="flex items-start gap-1 border-l-4 border-indigo-200 pl-3 italic text-slate-700">
              <span className="flex-1">“{context}”</span>
              <SpeakButton text={context} />
            </blockquote>
          )}
          {a.context_meaning_vi && <p className="text-slate-700">→ {a.context_meaning_vi}</p>}
          {sourceUrl && yt && (
            <a href={sourceUrl} target="_blank" rel="noreferrer" className="inline-block text-sm font-medium text-indigo-600 hover:underline">
              ▶ {yt}
            </a>
          )}
        </Section>
      )}

      {a.patterns.length > 0 && (
        <Section title="Cấu trúc">
          <ul className="space-y-1">
            {a.patterns.map((p) => (
              <li key={p} className="rounded-lg bg-indigo-50/60 px-3 py-1.5 font-medium text-indigo-900">
                {p}
              </li>
            ))}
          </ul>
        </Section>
      )}

      <Section title="Ví dụ">
        <ul className="space-y-2.5">
          {a.examples.map((ex) => (
            <li key={ex.en}>
              <div className="flex items-start gap-1">
                <p className="flex-1 text-slate-900">{ex.en}</p>
                <SpeakButton text={ex.en} />
              </div>
              <p className="text-sm text-slate-500">{ex.vi}</p>
            </li>
          ))}
        </ul>
      </Section>

      {a.usage_notes_vi && (
        <Section title="Cách dùng">
          <p className="whitespace-pre-line text-slate-700">{a.usage_notes_vi}</p>
        </Section>
      )}

      {a.collocations.length > 0 && (
        <Section title="Hay đi với">
          <Chips items={a.collocations} />
        </Section>
      )}

      {(a.synonyms.length > 0 || a.antonyms.length > 0) && (
        <div className="grid gap-4 sm:grid-cols-2">
          {a.synonyms.length > 0 && (
            <Section title="Đồng nghĩa">
              <Chips items={a.synonyms} />
            </Section>
          )}
          {a.antonyms.length > 0 && (
            <Section title="Trái nghĩa">
              <Chips items={a.antonyms} />
            </Section>
          )}
        </div>
      )}

      {a.related_forms.length > 0 && (
        <Section title="Từ liên quan">
          <Chips items={a.related_forms} />
        </Section>
      )}

      {a.common_mistakes.length > 0 && (
        <Section title="Lỗi hay gặp">
          <ul className="list-disc space-y-1 pl-5 text-slate-700">
            {a.common_mistakes.map((m) => (
              <li key={m}>
                {/* AI sometimes marks wrong forms as ~~strikethrough~~ */}
                {m.split(/~~(.+?)~~/).map((part, i) =>
                  i % 2 ? (
                    <s key={i} className="text-red-600">
                      {part}
                    </s>
                  ) : (
                    part
                  ),
                )}
              </li>
            ))}
          </ul>
        </Section>
      )}

      {a.memory_tip_vi && (
        <div className="rounded-xl bg-amber-50 px-4 py-3 text-amber-900">
          <span className="font-semibold">💡 Mẹo nhớ: </span>
          {a.memory_tip_vi}
        </div>
      )}
    </div>
  );
}
