"use client";

import { speak } from "@/lib/client";

export function SpeakButton({ text, className = "" }: { text: string; className?: string }) {
  return (
    <button
      type="button"
      onClick={(e) => {
        e.stopPropagation();
        speak(text);
      }}
      title="Nghe phát âm"
      aria-label={`Nghe phát âm: ${text}`}
      className={`inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-full text-indigo-600 hover:bg-indigo-50 active:bg-indigo-100 ${className}`}
    >
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" className="h-5 w-5" aria-hidden>
        <path d="M11 5 6 9H2v6h4l5 4V5z" strokeLinejoin="round" />
        <path d="M15.5 8.5a5 5 0 0 1 0 7M19 5a10 10 0 0 1 0 14" strokeLinecap="round" />
      </svg>
    </button>
  );
}
