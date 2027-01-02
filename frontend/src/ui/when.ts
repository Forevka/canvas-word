// Times and days as somebody can still read them next week, in the language of the interface. In English with
// 12 or 24 hours and the day before or after the month as the browser's own language has it; other languages
// have one way for all of that.

import { say } from "../texts/en/history";
import { chosenLocale, textLocale } from "../texts/texts";

const part = (d: Date, options: Intl.DateTimeFormatOptions): string => new Intl.DateTimeFormat(textLocale(), options).format(d);
const capital = (s: string): string => s.charAt(0).toLocaleUpperCase(textLocale()) + s.slice(1);

const DAY_MS = 86_400_000;
export const sameDay = (a: number, b: number): boolean => new Date(a).toDateString() === new Date(b).toDateString();
const isYesterday = (t: number, now: number): boolean => {
  const d = new Date(now);
  return sameDay(t, new Date(d.getFullYear(), d.getMonth(), d.getDate() - 1).getTime());
};

/** `locale` is for tests; without it, the browser's. */
export function timesIn(locale = chosenLocale()) {
  const { hour12 } = new Intl.DateTimeFormat(locale, { hour: "numeric" }).resolvedOptions();
  const order = new Intl.DateTimeFormat(locale, { day: "numeric", month: "numeric" }).formatToParts(new Date(DAY_MS)).map((p) => p.type);
  const monthFirst = order.indexOf("month") < order.indexOf("day");
  const clock: Intl.DateTimeFormatOptions = hour12 ? { hour: "numeric", hourCycle: "h12" } : { hour: "2-digit", hourCycle: "h23" };

  /** "14:05" or "2:05 PM". */
  const time = (t: number, seconds = false): string => part(new Date(t), { ...clock, minute: "2-digit", ...(seconds ? { second: "2-digit" } : {}) });
  /** "22 December 2026" or "December 22, 2026". */
  const date = (t: number): string => {
    const d = new Date(t);
    if (chosenLocale()) return part(d, { day: "numeric", month: "long", year: "numeric" });
    const month = part(d, { month: "long" });
    return monthFirst ? `${month} ${d.getDate()}, ${d.getFullYear()}` : `${d.getDate()} ${month} ${d.getFullYear()}`;
  };
  return {
    time,
    date,
    /** For a heading: "Today", "Yesterday", "Tuesday, 22 December 2026". */
    day: (t: number, now: number): string => (sameDay(t, now) ? say("history.today") : isYesterday(t, now) ? say("history.yesterday") : `${capital(part(new Date(t), { weekday: "long" }))}, ${date(t)}`),
    /** On its own: "14:05", "Yesterday, 14:05", "22 December 2026". */
    short: (t: number, now: number): string => (sameDay(t, now) ? time(t) : isYesterday(t, now) ? say("history.yesterdayAt", { time: time(t) }) : date(t)),
  };
}
export type Times = ReturnType<typeof timesIn>;
