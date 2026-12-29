// The text of tables within a table. No op names a paragraph there: the row of the outermost table
// is put in as a whole, and says in `TableChange.texts` what was done to the text in it.

import type { Block, Document, Paragraph } from "./document";
import { applyOp, type ApplyResult, type MapPosition, type Op, type TextEdit } from "./ops";

/** The paragraphs that are in the tables among `blocks`, by their ids. */
export function innerParagraphs(blocks: readonly Block[], found = new Map<string, Paragraph>()): Map<string, Paragraph> {
  for (const b of blocks) {
    if (b.kind !== "table") continue;
    for (const row of b.rows) {
      for (const { blocks: own } of row.cells) {
        for (const p of own) if (p.kind === "paragraph" && !found.has(p.id)) found.set(p.id, p);
        innerParagraphs(own, found);
      }
    }
  }
  return found;
}

/** `blocks` with those paragraphs as they are in `now`. */
export function withInner(blocks: Block[], now: ReadonlyMap<string, Paragraph>): Block[] {
  const next = blocks.map((b): Block => {
    if (b.kind !== "table") return b;
    const rows = b.rows.map((row) => {
      const cells = row.cells.map((c) => {
        const own = c.blocks.map((p) => (p.kind === "paragraph" ? (now.get(p.id) ?? p) : p));
        const inside = withInner(own, now);
        return inside.every((x, i) => x === c.blocks[i]) ? c : { ...c, blocks: inside };
      });
      return cells.every((c, i) => c === row.cells[i]) ? row : { ...row, cells };
    });
    return rows.every((r, i) => r === b.rows[i]) ? b : { ...b, rows, revision: b.revision + 1 };
  });
  return next.every((b, i) => b === blocks[i]) ? blocks : next;
}

/** Makes these edits in `paragraphs`, and gives what came of each. One whose paragraph is gone does nothing. */
export function editTexts(paragraphs: Map<string, Paragraph>, texts: readonly TextEdit[]): { op: TextEdit; res: ApplyResult }[] {
  return texts.flatMap((op) => {
    const id = op.type === "insertRuns" ? op.at.blockId : op.blockId;
    const p = paragraphs.get(id);
    if (!p) return [];
    const res = applyOp({ blocks: [p], section: {} } as unknown as Document, op);
    paragraphs.set(id, res.doc.blocks[0] as Paragraph);
    return [{ op, res }];
  });
}

/** Where places in the text go, by one op after another. */
export function throughSteps(steps: MapPosition[]): MapPosition {
  return Object.assign((p: Parameters<MapPosition>[0]) => steps.reduce((at, step) => step(at), p), { steps });
}

/** `op`, one of a table within a table, with what came of it. */
export const stepOf = ({ op, res }: { op: Op; res: ApplyResult }): MapPosition => {
  const { mapPosition, inverse } = res;
  return Object.assign((p: Parameters<MapPosition>[0]) => mapPosition(p), { ...(mapPosition.inserted ? { inserted: mapPosition.inserted } : {}), ...(mapPosition.still ? { still: true } : {}), edit: { op, inverse } });
};
