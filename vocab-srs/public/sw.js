// Service worker: shows push notifications, flips quiz notifications, records answers, opens the app.

self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (event) => event.waitUntil(self.clients.claim()));

function show(title, opts) {
  return self.registration.showNotification(title, {
    icon: "/icon-192.png",
    badge: "/badge-96.png",
    ...opts,
  });
}

self.addEventListener("push", (event) => {
  let data = {};
  try {
    data = event.data ? event.data.json() : {};
  } catch {
    data = { body: event.data ? event.data.text() : "" };
  }
  event.waitUntil(
    show(data.title || "Sổ từ vựng", {
      body: data.body || "Có thẻ cần ôn",
      tag: data.tag || "review-reminder",
      renotify: !data.silent,
      silent: Boolean(data.silent),
      actions: data.actions || [],
      data: { url: data.url || "/review", reveal: data.reveal || null, cardId: data.cardId || null },
    }),
  );
});

function openApp(path) {
  const url = new URL(path || "/", self.location.origin).href;
  return self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((wins) => {
    for (const w of wins) {
      if (new URL(w.url).origin === self.location.origin && "focus" in w) {
        w.navigate(url);
        return w.focus();
      }
    }
    return self.clients.openWindow(url);
  });
}

/** Replace the question with its answer; offer Nhớ/Quên when it belongs to a due card. */
function reveal(n) {
  const d = n.data || {};
  // same tag + renotify:false replaces the question in place without another sound; not "silent",
  // because Android collapses silent notifications and hides their buttons
  return show(d.reveal.title, {
    body: d.reveal.body,
    tag: n.tag,
    renotify: false,
    actions: d.cardId
      ? [
          { action: "good", title: "Nhớ ✓" },
          { action: "again", title: "Quên ✗" },
        ]
      : [],
    data: { url: d.url, cardId: d.cardId, revealed: true },
  });
}

/** Record the answer as a review (the session cookie goes along with same-origin fetches). */
async function rate(n, rating) {
  const d = n.data || {};
  try {
    const res = await fetch("/api/review", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ cardId: d.cardId, rating }),
    });
    if (res.status === 401) {
      return show("Cần đăng nhập lại", { body: "Mở app để đăng nhập.", tag: n.tag, silent: true, data: { url: "/login" } });
    }
    const r = await res.json();
    if (!res.ok) throw new Error(r.error || res.status);
    return show(rating === 1 ? "Đã ghi: Quên" : "Đã ghi: Nhớ ✓", {
      body: `Thẻ này sẽ quay lại sau ${r.next}.`,
      tag: n.tag,
      silent: true,
      data: { url: "/review" },
    });
  } catch (e) {
    return show("Chưa ghi được câu trả lời", { body: String(e.message || e), tag: n.tag, silent: true, data: { url: d.url } });
  }
}

self.addEventListener("notificationclick", (event) => {
  const n = event.notification;
  const d = n.data || {};
  let work;
  if (event.action === "good") work = rate(n, 3);
  else if (event.action === "again") work = rate(n, 1);
  // "Xem đáp án", or a tap on a question that hasn't been flipped yet: replaced in place, not closed
  else if (d.reveal && !d.revealed && event.action !== "open") work = reveal(n);
  else {
    n.close();
    work = openApp(d.url);
  }
  event.waitUntil(work);
});
