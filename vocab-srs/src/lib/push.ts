import "server-only";
import * as webpush from "web-push";
import { db } from "./db";

let configured = false;

export function pushConfigured() {
  return Boolean(process.env.NEXT_PUBLIC_VAPID_PUBLIC_KEY && process.env.VAPID_PRIVATE_KEY);
}

function setup() {
  if (configured) return;
  if (!pushConfigured()) {
    throw new Error("Chưa cấu hình VAPID key (NEXT_PUBLIC_VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY).");
  }
  webpush.setVapidDetails(
    process.env.VAPID_SUBJECT || "mailto:admin@example.com",
    process.env.NEXT_PUBLIC_VAPID_PUBLIC_KEY!,
    process.env.VAPID_PRIVATE_KEY!,
  );
  configured = true;
}

export interface PushPayload {
  title: string;
  body: string;
  url?: string;
}

/** Sends to every saved device. Subscriptions that the browser has revoked are removed. */
export async function sendToAll(payload: PushPayload): Promise<{ sent: number; removed: number }> {
  setup();
  const store = db();
  const subs = await store.listPushSubs();
  let sent = 0;
  let removed = 0;
  await Promise.all(
    subs.map(async (s) => {
      try {
        await webpush.sendNotification(s.subscription as webpush.PushSubscription, JSON.stringify(payload), {
          TTL: 60 * 60 * 6,
        });
        sent++;
      } catch (e) {
        const code = (e as { statusCode?: number }).statusCode;
        if (code === 404 || code === 410) {
          await store.removePushSub(s.endpoint);
          removed++;
        } else {
          console.error("push failed", code, e);
        }
      }
    }),
  );
  return { sent, removed };
}
