import "server-only";
import { cacheLife } from "next/cache";
import { db } from "./db";

export interface WordPreview {
  headword: string;
  type: string;
  cefr: string;
  meaning_vi: string;
  meaning_en: string;
  example_en: string;
  example_vi: string;
}

/**
 * What a shared link shows in chat apps (title, description, preview image). Only the shared AI
 * analysis is used, never anyone's own notes. Word ids are random UUIDs, so only people who were
 * given a link can see it.
 */
export async function wordPreview(id: string): Promise<WordPreview | null> {
  "use cache";
  cacheLife("hours");
  if (!/^[0-9a-f-]{36}$/i.test(id)) return null;
  const w = await db().getSharedWord(id);
  if (!w) return null;
  const a = w.analysis;
  return {
    headword: a.headword,
    type: a.type,
    cefr: a.cefr,
    meaning_vi: a.meaning_vi,
    meaning_en: a.meaning_en,
    example_en: a.examples[0]?.en ?? "",
    example_vi: a.examples[0]?.vi ?? "",
  };
}
