import { NextResponse, type NextRequest } from "next/server";
import { jsonError, requireAuth } from "@/lib/auth";
import { db } from "@/lib/db";
import { sendToAll } from "@/lib/push";

/** POST { subscription }: save this device for notifications. */
export async function POST(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const { subscription } = (await req.json()) as { subscription?: { endpoint?: string } };
    if (!subscription?.endpoint) return NextResponse.json({ error: "subscription không hợp lệ" }, { status: 400 });
    await db().addPushSub({ endpoint: subscription.endpoint, subscription });
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e);
  }
}

/** DELETE { endpoint }: stop notifications for this device. */
export async function DELETE(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const { endpoint } = (await req.json()) as { endpoint?: string };
    if (endpoint) await db().removePushSub(endpoint);
    return NextResponse.json({ ok: true });
  } catch (e) {
    return jsonError(e);
  }
}

/** PUT: send a test notification to every device. */
export async function PUT(req: NextRequest) {
  const denied = requireAuth(req);
  if (denied) return denied;
  try {
    const r = await sendToAll({
      title: "Thông báo thử ✅",
      body: "Thông báo đã hoạt động. Bạn sẽ được nhắc ôn từ đúng giờ đã chọn.",
      url: "/review",
    });
    return NextResponse.json(r);
  } catch (e) {
    return jsonError(e);
  }
}
