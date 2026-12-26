// A list of sources is laid out as its entries (shared/display.ts). Afterwards they are the one
// block that the model has.
import type { LayoutTree, PlacedBlock } from "./layoutTree";

/** `entries`: the paragraphs of lists of sources, and the block that each stands for. */
export function placeLists(tree: LayoutTree, entries: ReadonlyMap<string, string>): void {
  const visit = (blocks: PlacedBlock[], rightOf: (b: PlacedBlock) => number): void => {
    for (const b of blocks) {
      const list = entries.get(b.blockId);
      if (list !== undefined) {
        const last = b.lines[b.lines.length - 1];
        b.blockId = list;
        // The first line of an entry stands out to the left.
        const x = Math.min(b.x, ...b.lines.map((l) => b.x + (l.fragments[0]?.x ?? 0)));
        b.derived = { x, width: Math.max(0, rightOf(b) - x), height: last ? last.y + last.height : 0 };
      }
      if (b.table) for (const row of b.table.rows) for (const cell of row.cells) visit(cell.blocks, () => cell.x + cell.width);
    }
  };
  for (const page of tree.pages) visit(page.blocks, (b) => {
    const column = page.regions?.filter((r) => r.top <= b.y + 0.5).at(-1)?.columns.find((c) => b.x < c.x + c.width);
    return column ? column.x + column.width : page.widthPx - page.marginPx.right;
  });
}
