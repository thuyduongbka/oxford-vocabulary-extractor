/** Vietnamese names for the word types the AI writes in English ("noun", "phrasal verb", …). */
const VI: Record<string, string> = {
  noun: "danh từ",
  verb: "động từ",
  adjective: "tính từ",
  adverb: "trạng từ",
  preposition: "giới từ",
  conjunction: "liên từ",
  pronoun: "đại từ",
  determiner: "từ hạn định",
  interjection: "thán từ",
  idiom: "thành ngữ",
  "phrasal verb": "cụm động từ",
  collocation: "cụm từ cố định",
  expression: "cách diễn đạt",
  slang: "tiếng lóng",
  word: "từ",
};

/** "noun, verb" -> "danh từ, động từ"; a type it does not know is shown as written. */
export function typeLabel(type: string): string {
  return type
    .split(/\s*[,/|]\s*/)
    .filter(Boolean)
    .map((t) => VI[t.trim().toLowerCase()] ?? t.trim())
    .join(", ");
}
