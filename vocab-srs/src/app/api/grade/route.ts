import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { gradeAnswer } from "@/lib/llm";

export const maxDuration = 60;

/** POST { phrase, task, expected, answer }: AI feedback on a typed answer. */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const b = (await req.json()) as { phrase?: string; task?: string; expected?: string; answer?: string };
    if (!b.phrase || !b.task || !b.expected || !b.answer?.trim()) {
      return NextResponse.json({ error: "Thiếu dữ liệu để chấm" }, { status: 400 });
    }
    const grade = await gradeAnswer(await db().getSettings(userId), {
      phrase: b.phrase.slice(0, 200),
      task: b.task.slice(0, 500),
      expected: b.expected.slice(0, 500),
      answer: b.answer.slice(0, 500),
    });
    return NextResponse.json({ grade });
  } catch (e) {
    return jsonError(e, 502);
  }
}
