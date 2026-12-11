import "server-only";
import { readFile } from "node:fs/promises";
import { join } from "node:path";

// Be Vietnam Pro (SIL OFL, assets/fonts): the default image font has no Vietnamese diacritics
const dir = join(process.cwd(), "assets/fonts");
const [bold, regular] = await Promise.all([
  readFile(join(dir, "BeVietnamPro-Bold.ttf")),
  readFile(join(dir, "BeVietnamPro-Regular.ttf")),
]);

export const ogFonts = [
  { name: "BeVietnamPro", data: bold, weight: 700 as const, style: "normal" as const },
  { name: "BeVietnamPro", data: regular, weight: 400 as const, style: "normal" as const },
];

export function clip(s: string, n: number) {
  return s.length > n ? `${s.slice(0, n - 1).trimEnd()}…` : s;
}
