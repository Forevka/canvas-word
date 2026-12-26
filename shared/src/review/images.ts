// Images that only the review layer holds: in a deleted table or row, which rejecting the
// deletion puts back.

import type { Block, ImageBlock } from "../model/document";
import type { Op } from "../model/ops";
import type { ReviewLayer } from "./model";

const inBlocks = (blocks: readonly Block[], fn: (img: ImageBlock) => void): void => {
  for (const b of blocks) {
    if (b.kind === "image") fn(b);
    else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) inBlocks(cell.blocks, fn);
  }
};

const inOp = (op: Op, fn: (img: ImageBlock) => void): void => {
  if (op.type === "insertBlock") inBlocks([op.block], fn);
  else if (op.type === "insertTableColumn") for (const cell of op.cells) inBlocks(cell.blocks, fn);
  else if (op.type === "setTableStructure") for (const row of op.rows) for (const cell of row.cells) inBlocks(cell.blocks, fn);
  else if (op.type === "insertTableRow") for (const cell of op.row.cells) inBlocks(cell.blocks, fn);
};

/** Visit them in a layer that is sound (sound.ts); `fn` may change what it is given. */
export function forEachReviewImage(review: ReviewLayer, fn: (img: ImageBlock) => void): void {
  for (const { structural } of review.suggestions) {
    if (!structural) continue;
    inOp(structural.op, fn);
    inOp(structural.inverse, fn);
  }
}
