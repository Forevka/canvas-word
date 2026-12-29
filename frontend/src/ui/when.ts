// Times and days as somebody can still read them next week: in English, as the editor is, but with
// 12 or 24 hours and the day before or after the month as the browser's own language has it.

const part = (d: Date, options: Intl.DateTimeFormatOptions): string => new Intl.DateTimeFormat("en-US", options).format(d);

const DAY_MS = 86_400_000;
export const sameDay = (a: number, b: number): boolean => new Date(a).toDateString() === new Date(b).toDateString();
const isYesterday = (t: number, now: number): boolean => {
  const d = new Date(now);
  return sameDay(t, new Date(d.getFullYear(), d.getMonth(), d.getDate() - 1).getTime());
};

/** `locale` is for tests; without it, the browser's. */
export function timesIn(locale?: string) {
  const { hour12 } = new Intl.DateTimeFormat(locale, { hour: "numeric" }).resolvedOptions();
  const order = new Intl.DateTimeFormat(locale, { day: "numeric", month: "numeric" }).formatToParts(new Date(DAY_MS)).map((p) => p.type);
  const monthFirst = order.indexOf("month") < order.indexOf("day");
  const clock: Intl.DateTimeFormatOptions = hour12 ? { hour: "numeric", hourCycle: "h12" } : { hour: "2-digit", hourCycle: "h23" };

  /** "14:05" or "2:05 PM". */
  const time = (t: number, seconds = false): string => part(new Date(t), { ...clock, minute: "2-digit", ...(seconds ? { second: "2-digit" } : {}) });
  /** "22 December 2026" or "December 22, 2026". */
  const date = (t: number): string => {
    const d = new Date(t);
    const month = part(d, { month: "long" });
    return monthFirst ? `${month} ${d.getDate()}, ${d.getFullYear()}` : `${d.getDate()} ${month} ${d.getFullYear()}`;
  };
  return {
    time,
    date,
    /** For a heading: "Today", "Yesterday", "Tuesday, 22 December 2026". */
    day: (t: number, now: number): string => (sameDay(t, now) ? "Today" : isYesterday(t, now) ? "Yesterday" : `${part(new Date(t), { weekday: "long" })}, ${date(t)}`),
    /** On its own: "14:05", "Yesterday, 14:05", "22 December 2026". */
    short: (t: number, now: number): string => (sameDay(t, now) ? time(t) : isYesterday(t, now) ? `Yesterday, ${time(t)}` : date(t)),
  };
}
export type Times = ReturnType<typeof timesIn>;
