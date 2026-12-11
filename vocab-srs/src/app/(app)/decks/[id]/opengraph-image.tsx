import { ImageResponse } from "next/og";
import { clip, ogFonts } from "@/lib/og-fonts";
import { deckPreview } from "@/lib/share";

export const alt = "Bộ thẻ từ vựng";
export const size = { width: 1200, height: 630 };
export const contentType = "image/png";

export default async function Image({ params }: { params: Promise<{ id: string }> }) {
  const { id } = await params;
  const d = /^[0-9a-f-]{36}$/i.test(id) ? await deckPreview(id) : null;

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
            padding: "44px 56px",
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
            Sổ từ vựng · Bộ thẻ
          </div>
          <div style={{ display: "flex", marginTop: 22, fontSize: 72, fontWeight: 700, color: "#0f172a", lineHeight: 1.1 }}>
            {clip(d?.name ?? "Bộ thẻ", 32)}
          </div>
          {d && (
            <div style={{ display: "flex", marginTop: 8, fontSize: 32, color: "#4f46e5", fontWeight: 700 }}>
              {d.count} từ vựng
            </div>
          )}
          <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: "auto" }}>
            {(d?.sample ?? []).slice(0, 3).map((w) => (
              <div key={w.headword} style={{ display: "flex", gap: 16, fontSize: 28, alignItems: "baseline" }}>
                <span style={{ fontWeight: 700, color: "#334155" }}>{clip(w.headword, 34)}</span>
                <span style={{ color: "#94a3b8" }}>{clip(w.meaning_vi, 44)}</span>
              </div>
            ))}
          </div>
        </div>
      </div>
    ),
    { ...size, fonts: ogFonts },
  );
}
