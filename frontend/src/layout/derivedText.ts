// Citations and lists of sources are laid out as what they say (shared/citations/derive.ts),
// which is other text than the model has. Afterwards their places are put back into the model's:
// offsets of the text around and inside a citation, and the paragraphs of a list of sources as
// one block.
import { modelOffset, type DisplayDocument, type Stretch } from "@cw/shared";
import type { LayoutTree, LineBox, PlacedBlock } from "./layoutTree";

/** A laid out line is kept for as long as its paragraph shows the same, so this can be too. */
const mapped = new WeakMap<LineBox, LineBox>();
const done = new WeakSet<LineBox>();

function mapLine(line: LineBox, stretches: readonly Stretch[]): LineBox {
  const known = done.has(line) ? line : mapped.get(line);
  if (known) return known;
  const out: LineBox = {
    ...line,
    fragments: line.fragments.map((f) => {
      const startOffset = modelOffset(stretches, f.startOffset);
      const endOffset = modelOffset(stretches, f.endOffset);
      const { offsetMap, ...rest } = f;
      const inside = stretches.some((s) => f.startOffset < s.shownEnd && f.endOffset > s.shown);
      if (!inside) return { ...rest, startOffset, endOffset, ...(offsetMap ? { offsetMap } : {}) };
      const map = Array.from({ length: f.text.length + 1 }, (_, i) => modelOffset(stretches, f.startOffset + (offsetMap?.[i] ?? i)) - startOffset);
      return { ...rest, startOffset, endOffset, offsetMap: map };
    }),
  };
  if (line.emptyOffset !== undefined) out.emptyOffset = modelOffset(stretches, line.emptyOffset);
  mapped.set(line, out);
  done.add(out);
  return out;
}

export function mapDerivedText(tree: LayoutTree, display: DisplayDocument): void {
  const visit = (blocks: PlacedBlock[] | undefined, right: number): void => {
    for (const b of blocks ?? []) {
      const list = display.entries.get(b.blockId);
      if (list !== undefined) {
        const last = b.lines[b.lines.length - 1];
        b.blockId = list;
        // The first line of an entry stands out to the left.
        const x = Math.min(b.x, ...b.lines.map((l) => b.x + (l.fragments[0]?.x ?? 0)));
        b.derived = { x, width: Math.max(0, right - x), height: last ? last.y + last.height : 0 };
        continue;
      }
      const stretches = display.stretches.get(b.blockId);
      if (stretches) b.lines = b.lines.map((l) => mapLine(l, stretches));
      if (b.table) for (const row of b.table.rows) for (const cell of row.cells) visit(cell.blocks, cell.x + cell.width);
      if (b.shape?.text) visit(b.shape.text.blocks, b.shape.width);
    }
  };
  for (const page of tree.pages) {
    const right = page.widthPx - page.marginPx.right;
    visit(page.blocks, right);
    visit(page.header, right);
    visit(page.footer, right);
  }
}
