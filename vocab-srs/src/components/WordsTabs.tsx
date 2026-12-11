"use client";

import Link from "next/link";
import { usePathname } from "next/navigation";

/** "Từ" | "Bộ thẻ" switch at the top of the notebook pages. */
export function WordsTabs() {
  const path = usePathname();
  const tabs = [
    { href: "/words", label: "Từ" },
    { href: "/decks", label: "Bộ thẻ" },
  ];
  return (
    <div className="grid w-fit grid-cols-2 rounded-xl bg-slate-200/70 p-1 text-sm font-semibold">
      {tabs.map((t) => {
        const on = path === t.href || path.startsWith(t.href + "/");
        return (
          <Link
            key={t.href}
            href={t.href}
            className={`rounded-lg px-4 py-1.5 text-center ${on ? "bg-white text-slate-900 shadow-sm" : "text-slate-500"}`}
          >
            {t.label}
          </Link>
        );
      })}
    </div>
  );
}
