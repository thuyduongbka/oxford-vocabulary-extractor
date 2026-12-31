import type { Metadata } from "next";
import { Suspense } from "react";

export const metadata: Metadata = {
  title: "Báo cáo học tập · Sổ từ vựng",
  description: "Chuỗi ngày học, số lượt ôn, tỉ lệ nhớ và mức độ thuộc từ.",
  // a secret link: keep it out of search engines
  robots: { index: false, follow: false },
};

export default function SharedReportLayout({ children }: LayoutProps<"/r/[token]">) {
  // the page reads the token from the URL, which needs a Suspense boundary
  return <Suspense>{children}</Suspense>;
}
