import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { ImageResponse } from "next/og";
import { wordPreview } from "@/lib/share";

export const alt = "Thẻ từ vựng";
export const size = { width: 1200, height: 630 };
export const contentType = "image/png";

// Be Vietnam Pro (SIL OFL): the default font has no Vietnamese diacritics
const fontDir = join(process.cwd(), "assets/fonts");
const [bold, regular] = await Promise.all([
  readFile(join(fontDir, "BeVietnamPro-Bold.ttf")),
  readFile(join(fontDir, "BeVietnamPro-Regular.ttf")),
]);

function clip(s: string, n: number) {
  return s.length > n ? `${s.slice(0, n - 1).trimEnd()}…` : s;
}

export default async function Image({ params }: { params: Promise<{ id: string }> }) {
  const { id } = await params;
  const w = await wordPreview(id);
  const headword = clip(w?.headword ?? "Sổ từ vựng", 48);
  const long = headword.length > 26;

  return new ImageResponse(
    (
      <div
        style={{
          width: "100%",
          height: "100%",
          display: "flex",
          padding: 48,
          background: "linear-gradient(135deg, #4f46e5 0%, #7c3aed 100%)",
          fontFamily: "BeVietnamPro",
        }}
      >
        <div
          style={{
            flex: 1,
            display: "flex",
            flexDirection: "column",
            background: "white",
            borderRadius: 36,
            padding: "48px 56px",
            boxShadow: "0 20px 60px rgba(0,0,0,0.25)",
          }}
        >
          <div style={{ display: "flex", alignItems: "center", gap: 14, color: "#64748b", fontSize: 28 }}>
            <div
              style={{
                display: "flex",
                alignItems: "center",
                justifyContent: "center",
                width: 48,
                height: 48,
                borderRadius: 12,
                background: "#4f46e5",
                color: "white",
                fontSize: 24,
                fontWeight: 700,
              }}
            >
              Aa
            </div>
            Sổ từ vựng
            {w?.type && (
              <div style={{ display: "flex", marginLeft: 12, padding: "4px 14px", borderRadius: 10, background: "#eef2ff", color: "#4338ca", fontSize: 24 }}>
                {clip(w.type, 20)}
              </div>
            )}
            {w?.cefr && (
              <div style={{ display: "flex", padding: "4px 14px", borderRadius: 10, background: "#fffbeb", color: "#b45309", fontSize: 24, fontWeight: 700 }}>
                {clip(w.cefr, 4)}
              </div>
            )}
          </div>

          <div style={{ display: "flex", marginTop: 28, fontSize: long ? 64 : 84, fontWeight: 700, color: "#0f172a", lineHeight: 1.1 }}>
            {headword}
          </div>

          {w && (
            <div style={{ display: "flex", marginTop: 20, fontSize: 40, color: "#4f46e5", fontWeight: 700, lineHeight: 1.3 }}>
              {clip(w.meaning_vi, 70)}
            </div>
          )}

          {w?.example_en && (
            <div
              style={{
                display: "flex",
                flexDirection: "column",
                marginTop: "auto",
                paddingLeft: 24,
                borderLeft: "6px solid #c7d2fe",
              }}
            >
              <div style={{ display: "flex", fontSize: 30, color: "#334155", fontStyle: "italic" }}>
                “{clip(w.example_en, 90)}”
              </div>
              {w.example_vi && (
                <div style={{ display: "flex", marginTop: 6, fontSize: 24, color: "#94a3b8" }}>{clip(w.example_vi, 100)}</div>
              )}
            </div>
          )}
        </div>
      </div>
    ),
    {
      ...size,
      fonts: [
        { name: "BeVietnamPro", data: bold, weight: 700, style: "normal" },
        { name: "BeVietnamPro", data: regular, weight: 400, style: "normal" },
      ],
    },
  );
}
