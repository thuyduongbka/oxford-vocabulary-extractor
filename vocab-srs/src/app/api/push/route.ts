import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireUser } from "@/lib/auth";
import { db } from "@/lib/db";
import { sendToSubs } from "@/lib/push";

/** POST { subscription }: save this device for notifications. */
export async function POST(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { subscription } = (await req.json()) as { subscription?: { endpoint?: string } };
    if (!subscription?.endpoint) return NextResponse.json({ error: "subscription không hợp lệ" }, { status: 400 });
    await db().addPushSub({ endpoint: subscription.endpoint, user_id: userId, subscription });
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e);
  }
}

/** DELETE { endpoint }: stop notifications for this device. */
export async function DELETE(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const { endpoint } = (await req.json()) as { endpoint?: string };
    const store = db();
    const mine = (await store.listPushSubs(userId)).some((s) => s.endpoint === endpoint);
    if (endpoint && mine) await store.removePushSub(endpoint);
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e);
  }
}

/** PUT: send a test notification to every device of this user. */
export async function PUT(req: NextRequest) {
  const userId = requireUser(req);
  if (userId instanceof NextResponse) return userId;
  try {
    const r = await sendToSubs(await db().listPushSubs(userId), {
      title: "Thông báo thử ✅",
      body: "Thông báo đã hoạt động. Bạn sẽ được nhắc ôn từ đúng giờ đã chọn.",
      url: "/review",
    });
    return NextResponse.json(r);
  } catch (e) {
    return jsonError(e);
  }
}
