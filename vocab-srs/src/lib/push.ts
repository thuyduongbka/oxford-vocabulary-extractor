import "server-only";
import * as webpush from "web-push";
import { db, type PushSub } from "./db";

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
  /** notifications with the same tag replace each other */
  tag?: string;
  silent?: boolean;
  /** buttons on the notification; the service worker handles "reveal", "good", "again", "open" */
  actions?: { action: string; title: string }[];
  /** shown in place of the question when "reveal" is pressed */
  reveal?: { title: string; body: string };
  /** card rated by the "good"/"again" buttons after revealing */
  cardId?: string;
}

/** Sends to the given devices. Subscriptions that the browser has revoked are removed. */
export interface SendResult {
  sent: number;
  removed: number;
  /** push-service rejections other than "subscription gone", e.g. 403 when VAPID keys don't match */
  errors: string[];
}

export async function sendToSubs(subs: PushSub[], payload: PushPayload): Promise<SendResult> {
  setup();
  const store = db();
  let sent = 0;
  let removed = 0;
  const errors: string[] = [];
  await Promise.all(
    subs.map(async (s) => {
      try {
        await webpush.sendNotification(s.subscription as webpush.PushSubscription, JSON.stringify(payload), {
          TTL: 60 * 60 * 6,
          // without this, Android in battery-saving (Doze) mode may hold the message for hours
          urgency: "high",
        });
        sent++;
      } catch (e) {
        const { statusCode: code, body } = e as { statusCode?: number; body?: string };
        if (code === 404 || code === 410) {
          await store.removePushSub(s.endpoint);
          removed++;
        } else {
          console.error("push failed", code, e);
          errors.push(`${code ?? "?"} ${String(body ?? (e as Error).message ?? "").slice(0, 120)}`.trim());
        }
      }
    }),
  );
  return { sent, removed, errors };
}
