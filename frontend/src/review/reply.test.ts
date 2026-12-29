import { describe, expect, it } from "vitest";
import { applyReviewOp, DEFAULT_CHAR_STYLE, emptyReview, type Comment, type ReviewLayer, type ReviewOp, type ThreadStatus } from "@cw/shared";
import { fittingReview, undoingReview } from "./reply";

const said = (id: string): Comment => ({ id, author: { id: "ada", firstName: "Ada", lastName: "" }, body: [{ text: id, style: DEFAULT_CHAR_STYLE }], createdAt: 1 });
const at = { blockId: "p", offset: 0 };
const thread = (status: ThreadStatus): ReviewLayer => ({ ...emptyReview("d"), threads: [{ id: "t", anchor: { start: at, end: at }, status, comments: [said("first")] }] });
const reply = (id: string): ReviewOp => ({ type: "addComment", threadId: "t", c: said(id) });
const after = (layer: ReviewLayer, ...ops: ReviewOp[]): ReviewLayer => ops.reduce((l, op) => applyReviewOp(l, op).layer, layer);
const shown = ({ threads: [t] }: ReviewLayer): string => `${t!.status}: ${t!.comments.map((c) => c.id).join(", ")}`;

describe("undoing a reply", () => {
  it("resolves the comment again that it had opened", () => {
    for (const status of ["resolved", "open"] as const) {
      const before = thread(status);
      const undo = undoingReview(before, reply("mine"));
      const now = after(before, reply("mine"));
      expect(shown(now)).toBe("open: first, mine");
      const undone = after(now, ...fittingReview(now, undo));
      expect(shown(undone)).toBe(`${status}: first`);
      const again = after(undone, reply("mine"));
      expect(shown(after(again, ...fittingReview(again, undo)))).toBe(`${status}: first`);
    }
  });

  it("leaves it open where somebody else has answered meanwhile", () => {
    const before = thread("resolved");
    const now = after(before, reply("mine"), reply("theirs"));
    expect(shown(after(now, ...fittingReview(now, undoingReview(before, reply("mine")))))).toBe("open: first, theirs");
  });

  it("changes nothing for others", () => {
    const before = thread("open");
    const resolve: ReviewOp = { type: "setThreadStatus", threadId: "t", status: "resolved" };
    const now = after(before, resolve);
    expect(shown(after(now, ...fittingReview(now, undoingReview(before, resolve))))).toBe("open: first");
  });
});
