// Generates the PWA icons in public/. Run: node scripts/make-icons.mjs
import sharp from "sharp";

const full = (size) => `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 512 512">
  <rect width="512" height="512" fill="#4f46e5"/>
  <rect x="120" y="104" width="272" height="320" rx="28" fill="#ffffff"/>
  <rect x="120" y="104" width="44" height="320" rx="14" fill="#c7d2fe"/>
  <text x="278" y="300" font-family="Arial, Helvetica, sans-serif" font-size="150" font-weight="700" text-anchor="middle" fill="#4f46e5">Aa</text>
  <path d="M330 104v96l-24-18-24 18v-96z" fill="#f59e0b"/>
</svg>`;

const badge = `<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 96 96">
  <text x="48" y="66" font-family="Arial, Helvetica, sans-serif" font-size="52" font-weight="700" text-anchor="middle" fill="#ffffff">Aa</text>
</svg>`;

for (const [name, size] of [["icon-192.png", 192], ["icon-512.png", 512], ["apple-touch-icon.png", 180]]) {
  await sharp(Buffer.from(full(size))).png().toFile(`public/${name}`);
}
await sharp(Buffer.from(badge)).png().toFile("public/badge-96.png");
console.log("icons written");
