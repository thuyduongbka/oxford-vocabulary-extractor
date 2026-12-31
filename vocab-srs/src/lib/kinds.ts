import type { CardKind } from "./types";

/** The card types in the order they are listed, with their Vietnamese names. */
export const KIND_LABEL: Record<CardKind, string> = {
  recognition: "Nhớ nghĩa",
  recall: "Gõ từ",
  listen: "Nghe từ",
  cloze: "Điền chỗ trống",
  dictation: "Nghe chép",
  order: "Xếp câu",
};

export const CARD_KINDS = Object.keys(KIND_LABEL) as CardKind[];
