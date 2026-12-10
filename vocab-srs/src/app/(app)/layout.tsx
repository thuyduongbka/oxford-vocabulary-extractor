import Link from "next/link";
import { Suspense } from "react";
import { BottomNav, TopNav } from "@/components/Nav";

export default function AppLayout({ children }: { children: React.ReactNode }) {
  return (
    <>
      <header className="sticky top-0 z-20 border-b border-slate-200 bg-white/90 pt-[env(safe-area-inset-top)] backdrop-blur">
        <div className="mx-auto flex h-14 max-w-2xl items-center justify-between px-4">
          <Link href="/" className="flex items-center gap-2 font-bold text-slate-900">
            <span className="flex h-8 w-8 items-center justify-center rounded-lg bg-indigo-600 text-sm text-white">Aa</span>
            Sổ từ vựng
          </Link>
          <Suspense>
            <TopNav />
          </Suspense>
        </div>
      </header>
      <main className="mx-auto w-full max-w-2xl px-4 pb-28 pt-5 sm:pb-12">
        <Suspense>{children}</Suspense>
      </main>
      <Suspense>
        <BottomNav />
      </Suspense>
    </>
  );
}
