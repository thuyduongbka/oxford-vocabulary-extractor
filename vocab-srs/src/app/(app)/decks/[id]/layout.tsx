import type { Metadata } from "next";
import { deckPreview } from "@/lib/share";

export async function generateMetadata({ params }: LayoutProps<"/decks/[id]">): Promise<Metadata> {
  const { id } = await params;
  const d = /^[0-9a-f-]{36}$/i.test(id) ? await deckPreview(id) : null;
  if (!d) return { title: "Sổ từ vựng" };
  const title = `Bộ thẻ “${d.name}” · ${d.count} từ`;
  const description = d.sample.map((w) => w.headword).join(", ");
  return {
    title,
    description,
    openGraph: { title, description, siteName: "Sổ từ vựng", type: "article" },
    twitter: { card: "summary_large_image", title, description },
  };
}

export default function DeckLayout({ children }: LayoutProps<"/decks/[id]">) {
  return children;
}
