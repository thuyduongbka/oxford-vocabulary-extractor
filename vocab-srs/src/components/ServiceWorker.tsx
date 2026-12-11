"use client";

import { useEffect } from "react";

/** Registers /sw.js (needed for push notifications and "install to home screen"). */
export function ServiceWorker() {
  useEffect(() => {
    if ("serviceWorker" in navigator) {
      navigator.serviceWorker
        .register("/sw.js", { scope: "/", updateViaCache: "none" })
        // an installed app can stay open for days: check for a new sw.js every time it starts
        .then((reg) => reg.update())
        .catch(() => {});
    }
  }, []);
  return null;
}
