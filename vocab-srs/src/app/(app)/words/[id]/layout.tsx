import type { Metadata } from "next";
import { wordPreview } from "@/lib/share";

export async function generateMetadata({ params }: LayoutProps<"/words/[id]">): Promise<Metadata> {
  const { id } = await params;
  const w = await wordPreview(id);
  if (!w) return { title: "Sổ từ vựng" };
  const title = `${w.headword}: ${w.meaning_vi}`;
  const description = w.example_en ? `“${w.example_en}”` : w.meaning_en;
  return {
    title,
    description,
    openGraph: { title, description, siteName: "Sổ từ vựng", type: "article" },
    twitter: { card: "summary_large_image", title, description },
  };
}

export default function WordLayout({ children }: LayoutProps<"/words/[id]">) {
  return children;
}
