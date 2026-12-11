"use client";

import { useState } from "react";

export interface DeckOption {
  id: string;
  name: string;
}

/**
 * Chips to choose which decks (bộ thẻ) a word goes in. `newNames` are decks that don't exist yet
 * (typed by the user or suggested by the AI); they are created on save.
 */
export function DeckPicker({
  decks,
  selected,
  newNames,
  onChange,
  suggested = [],
}: {
  decks: DeckOption[];
  selected: string[];
  newNames: string[];
  onChange: (selected: string[], newNames: string[]) => void;
  /** names the AI suggested, marked with ✨ */
  suggested?: string[];
}) {
  const [adding, setAdding] = useState(false);
  const [name, setName] = useState("");
  const isSuggested = (n: string) => suggested.some((s) => s.toLowerCase() === n.toLowerCase());

  function add() {
    const n = name.replace(/\s+/g, " ").trim().slice(0, 40);
    setName("");
    setAdding(false);
    if (!n) return;
    const existing = decks.find((d) => d.name.toLowerCase() === n.toLowerCase());
    if (existing) {
      if (!selected.includes(existing.id)) onChange([...selected, existing.id], newNames);
    } else if (!newNames.some((x) => x.toLowerCase() === n.toLowerCase())) {
      onChange(selected, [...newNames, n]);
    }
  }

  const chip = (on: boolean) =>
    `inline-flex items-center gap-1 rounded-full px-3 py-1 text-sm font-medium ring-1 ${
      on ? "bg-indigo-600 text-white ring-indigo-600" : "bg-white text-slate-600 ring-slate-200 hover:bg-slate-50"
    }`;

  return (
    <div className="flex flex-wrap items-center gap-1.5">
      {decks.map((d) => {
        const on = selected.includes(d.id);
        return (
          <button
            key={d.id}
            type="button"
            className={chip(on)}
            onClick={() => onChange(on ? selected.filter((x) => x !== d.id) : [...selected, d.id], newNames)}
          >
            {on ? "✓ " : ""}
            {isSuggested(d.name) && "✨ "}
            {d.name}
          </button>
        );
      })}
      {newNames.map((n) => (
        <button
          key={n}
          type="button"
          className={chip(true)}
          onClick={() => onChange(selected, newNames.filter((x) => x !== n))}
          title="Bộ mới, sẽ được tạo khi lưu. Bấm để bỏ."
        >
          ✓ {isSuggested(n) && "✨ "}
          {n} <span className="text-xs opacity-80">(mới)</span>
        </button>
      ))}
      {adding ? (
        <input
          autoFocus
          className="rounded-full border border-indigo-300 px-3 py-1 text-sm outline-none"
          placeholder="Tên bộ thẻ…"
          value={name}
          maxLength={40}
          onChange={(e) => setName(e.target.value)}
          onBlur={add}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              add();
            }
            if (e.key === "Escape") setAdding(false);
          }}
        />
      ) : (
        <button type="button" className={`${chip(false)} border-dashed`} onClick={() => setAdding(true)}>
          + Bộ mới
        </button>
      )}
    </div>
  );
}
