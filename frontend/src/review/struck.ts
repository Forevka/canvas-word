// Text that is suggested as deleted. It is still in the document, but for whoever goes on
// writing it is gone: keys pass over it, and Find doesn't find it.
import { rangesOf, type ReviewLayer } from "@cw/shared";

export interface Stretch {
  start: number;
  end: number;
}

/** Where a paragraph has such text, from its start on. */
export function struckIn(review: ReviewLayer | undefined, blockId: string): Stretch[] {
  const all = (review?.suggestions ?? [])
    .filter((s) => s.kind === "delete")
    .flatMap(rangesOf)
    .filter((r) => r.start.blockId === blockId && r.end.blockId === blockId)
    .map((r) => ({ start: r.start.offset, end: r.end.offset }))
    .sort((a, b) => a.start - b.start);
  const out: Stretch[] = [];
  for (const s of all) {
    const last = out.at(-1);
    if (last && s.start <= last.end) last.end = Math.max(last.end, s.end);
    else out.push({ ...s });
  }
  return out;
}

/** What of a stretch isn't struck. */
export function unstruck({ start, end }: Stretch, struck: readonly Stretch[]): Stretch[] {
  const out: Stretch[] = [];
  let from = start;
  for (const s of struck) {
    if (s.end <= from || s.start >= end) continue;
    if (s.start > from) out.push({ start: from, end: s.start });
    from = s.end;
  }
  if (from < end) out.push({ start: from, end });
  return out;
}
