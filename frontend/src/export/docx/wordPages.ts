// The page numbers that a table of contents and references to pages say in a file. Word shows
// what is stored there until somebody updates it, and its pages aren't always ours.
import type { Block, Document } from "@cw/shared";

/** In `carried` of a contents entry: the page that the file had there, and how much came before
 *  what it leads to. */
export const READ_PAGE = "w:pgNum";

/** How much there is before each block, roughly in characters. */
export function amountBefore(doc: Document): Map<string, number> {
  const out = new Map<string, number>();
  let at = 0;
  const walk = (blocks: readonly Block[]): void => {
    for (const b of blocks) {
      out.set(b.id, at);
      if (b.kind === "shape") for (const p of b.text?.blocks ?? []) out.set(p.id, at);
      if (b.kind === "paragraph") at += 60 + b.runs.reduce((n, r) => n + r.text.length, 0);
      else if (b.kind === "table") for (const row of b.rows) for (const c of row.cells) walk(c.blocks);
      else if (b.kind === "image" || b.kind === "shape") at += Math.round(b.heightPx * 3);
      else at += 100;
    }
  };
  walk(doc.blocks);
  return out;
}

/** Less than this doesn't usually move a heading to another page. */
const NEARLY = 400;

/** On which page a block is in Word, as far as can be told: what the file said if hardly
 *  anything has changed before it, or else as many pages after such a place as here. */
export function pagesInWord(doc: Document, pages: ReadonlyMap<string, string> | undefined): (blockId: string) => string | undefined {
  // Text in a text box is on the page of the box.
  const ours = pages && new Map(pages);
  const boxes = (blocks: readonly Block[], around?: string): void => {
    for (const b of blocks) {
      const page = ours!.get(b.id) ?? around;
      if (b.kind === "table") for (const row of b.rows) for (const c of row.cells) boxes(c.blocks, page);
      else if (b.kind === "shape" && page !== undefined) for (const p of b.text?.blocks ?? []) ours!.set(p.id, page);
    }
  };
  if (ours) boxes(doc.blocks);
  const before = amountBefore(doc);
  const known = doc.blocks.flatMap((b) => {
    if (b.kind !== "paragraph" || !b.style.tocEntry) return [];
    const { targetId } = b.style.tocEntry;
    const [, page, amount] = /^(\S+) (\d+)$/.exec(String(b.style.carried?.[READ_PAGE] ?? "")) ?? [];
    const at = before.get(targetId);
    return page && at !== undefined && Math.abs(at - Number(amount)) <= NEARLY ? [{ id: targetId, page, at }] : [];
  }).sort((a, b) => b.at - a.at);
  const asRead = new Map(known.map((k) => [k.id, k.page]));
  return (id) => {
    const read = asRead.get(id);
    if (read !== undefined) return read;
    const here = ours?.get(id);
    const at = before.get(id);
    const last = at === undefined ? undefined : known.find((k) => k.at <= at);
    const there = last && ours?.get(last.id);
    if (!here || !last || ![here, there ?? "", last.page].every((p) => /^\d+$/.test(p))) return here;
    return String(Math.max(Number(last.page), Number(here) - Number(there) + Number(last.page)));
  };
}
