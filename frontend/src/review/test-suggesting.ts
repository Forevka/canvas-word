import { acceptSuggestion, applyEdit, applyReviewOps, emptyReview, rebaseReview, wireOps, type DocSelection, type Document, type Op, type ReviewLayer, type UserInfo } from "@cw/shared";
import type { Command } from "../editor/state";
import { intercept } from "./intercept";

export const ME: UserInfo = { id: "u", firstName: "Ann", lastName: "Doe" };

/** An editor that suggests; what it stores and sends goes through JSON. */
export class Suggesting {
  review: ReviewLayer = emptyReview("d");
  selection: DocSelection;
  by = ME;
  private now = 1;
  constructor(public doc: Document) {
    const start = { blockId: doc.blocks[0]!.id, offset: 0 };
    this.selection = { anchor: start, focus: start };
  }
  apply(ops: readonly Op[]): void {
    for (const op of wireOps(ops)) {
      const done = applyEdit(this.doc, JSON.parse(JSON.stringify(op)) as Op);
      this.doc = done.doc;
      this.review = rebaseReview(this.review, done.mapPosition);
    }
  }
  run(command: Command): boolean {
    const t = command({ doc: this.doc, selection: this.selection, review: this.review, suggested: this.review } as Parameters<Command>[0]);
    if (!t) return false;
    const r = intercept(t, this.review, this.doc, this.by, this.now++);
    this.apply(r.core.ops);
    this.review = applyReviewOps(this.review, JSON.parse(JSON.stringify(r.reviewOps)) as typeof r.reviewOps);
    if (r.core.selectionAfter) this.selection = r.core.selectionAfter;
    return true;
  }
  settle(id: string, how: typeof acceptSuggestion): void {
    const r = how(this.doc, this.review, id)!;
    this.apply(r.ops);
    this.review = applyReviewOps(this.review, r.reviewOps);
  }
}
