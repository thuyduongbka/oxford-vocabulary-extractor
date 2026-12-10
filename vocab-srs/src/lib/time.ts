/** Helpers for "today" and "current hour" in the user's time zone (default Asia/Ho_Chi_Minh). */

function partsIn(tz: string, d: Date) {
  const parts = new Intl.DateTimeFormat("en-US", {
    timeZone: tz,
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hourCycle: "h23",
  }).formatToParts(d);
  const get = (t: string) => Number(parts.find((p) => p.type === t)?.value);
  return { y: get("year"), m: get("month"), d: get("day"), h: get("hour"), mi: get("minute"), s: get("second") };
}

/** Offset of `tz` from UTC in ms at instant `d` (e.g. +7h for Vietnam). */
function offsetMs(tz: string, d: Date) {
  const p = partsIn(tz, d);
  return Date.UTC(p.y, p.m - 1, p.d, p.h, p.mi, p.s) - Math.floor(d.getTime() / 1000) * 1000;
}

export function startOfDayIn(tz: string, now = new Date()): Date {
  const p = partsIn(tz, now);
  return new Date(Date.UTC(p.y, p.m - 1, p.d) - offsetMs(tz, now));
}

export function hourIn(tz: string, now = new Date()): number {
  return partsIn(tz, now).h;
}
