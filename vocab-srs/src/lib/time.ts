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

const pad = (n: number) => String(n).padStart(2, "0");

/** Local date ("2026-12-11") and minutes since midnight in `tz`. */
export function localTimeIn(tz: string, now = new Date()) {
  const p = partsIn(tz, now);
  return { date: `${p.y}-${pad(p.m)}-${pad(p.d)}`, minutes: p.h * 60 + p.mi };
}

/** Reminder times are "HH:MM" in 15-minute steps. */
export const TIME_STEP_MIN = 15;

export function parseTime(t: string): number | null {
  const m = /^(\d{2}):(\d{2})$/.exec(t);
  if (!m) return null;
  const min = Number(m[1]) * 60 + Number(m[2]);
  return Number(m[1]) < 24 && Number(m[2]) < 60 && min % TIME_STEP_MIN === 0 ? min : null;
}

export function formatTime(min: number) {
  return `${pad(Math.floor(min / 60))}:${pad(min % 60)}`;
}
