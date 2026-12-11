/** Choices shared by the settings page and the settings API (kept apart from types.ts so the
 * browser bundle doesn't pull in zod). */

/** Hours between word-of-the-moment notifications; 0 = off. */
export const WORD_INTERVALS = [0, 1, 2, 3, 4, 6, 8, 12];

export const WORD_STYLES = [
  { id: "info", label: "Từ + nghĩa + ví dụ" },
  { id: "quiz", label: "Đố → lật đáp án → Nhớ/Quên" },
  { id: "challenge", label: "Tự viết tiếng Anh (AI chấm)" },
] as const;
