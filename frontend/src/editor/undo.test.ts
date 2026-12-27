import { applyOps, transformBoth, type Document, type Op, type Paragraph, type SdtProps } from "@cw/shared";
import { applyEdit, restoreBookmarks } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { UndoManager } from "./undo";

/** Just enough editor: local edits, undo/redo, and a collaborator. */
class Editor {
  doc = {
    section: {},
    blocks: ["p", "q"].map((id) => ({ kind: "paragraph", id, revision: 0, runs: [{ text: id === "p" ? "abc" : "xyz", style: {} }], style: {} }) as unknown as Paragraph),
  } as unknown as Document;
  undoMgr = new UndoManager();
  time = 0;
  text(): string {
    return (this.doc.blocks as Paragraph[]).map((b) => b.runs.map((r) => r.text).join("")).join("|");
  }
  private run(ops: Op[]): Op[] {
    const inverses: Op[] = [];
    for (const op of ops) {
      const r = applyEdit(this.doc, op);
      inverses.unshift(r.inverse, ...restoreBookmarks(this.doc, r));
      this.doc = r.doc;
    }
    return inverses;
  }
  edit(...ops: Op[]): void {
    const at = { blockId: "p", offset: 1 };
    const inverseOps = this.run(ops);
    this.undoMgr.record({ ops, inverseOps, selectionBefore: { anchor: at, focus: at }, selectionAfter: null, origin: "typing", time: (this.time += 2000) });
  }
  remote(...ops: Op[]): void {
    this.doc = applyOps(this.doc, ops);
    this.undoMgr.rebase(ops);
  }
  undo(): void {
    const e = this.undoMgr.popUndo();
    if (e) e.ops = this.run(e.inverseOps);
  }
  redo(): void {
    const e = this.undoMgr.popRedo();
    if (e) e.inverseOps = this.run(e.ops);
  }
}
const ins = (offset: number, text: string, blockId = "p"): Op => ({ type: "insertText", at: { blockId, offset }, text });
const del = (start: number, end: number, blockId = "p"): Op => ({ type: "deleteRange", blockId, start, end });

describe("undo next to collaborators", () => {
  it("has nothing to undo or redo once the whole document was replaced", () => {
    const e = new Editor();
    e.edit(ins(3, "ME"));
    e.edit(ins(5, "!"));
    e.undo();
    e.undoMgr.clear();
    expect([e.undoMgr.canUndo, e.undoMgr.canRedo]).toEqual([false, false]);
  });

  it("undoes your own text, not what moved into its place", () => {
    const e = new Editor();
    e.edit(ins(3, "ME"));
    e.remote(ins(0, "them "));
    expect(e.text()).toBe("them abcME|xyz");
    e.undo();
    expect(e.text()).toBe("them abc|xyz");
    e.redo();
    expect(e.text()).toBe("them abcME|xyz");
  });

  it("works through several edits with others in between", () => {
    const e = new Editor();
    e.edit(ins(0, "1"));
    e.remote(ins(0, "a"));
    e.edit(ins(5, "2"));
    e.remote(ins(1, "b"));
    e.edit(del(0, 2));
    e.remote(ins(0, "c", "q"));
    const full = e.text();
    e.undo();
    e.undo();
    e.undo();
    expect(e.text()).toBe("ababc|cxyz");
    e.redo();
    e.redo();
    e.redo();
    expect(e.text()).toBe(full);
  });

  it("leaves a collaborator's words inside your deletion alone when redone", () => {
    const e = new Editor();
    e.edit(del(0, 3));
    e.undo();
    e.remote(ins(1, "NEW"));
    e.redo();
    expect(e.text()).toBe("NEW|xyz");
    e.undo();
    expect(e.text().replace("NEW", "")).toBe("abc|xyz");
  });

  it("moves the caret it restores", () => {
    const e = new Editor();
    e.edit(ins(1, "x"));
    e.remote(ins(0, "them "));
    expect(e.undoMgr.popUndo()!.selectionBefore!.anchor).toEqual({ blockId: "p", offset: 6 });
  });

  describe("puts bookmarks back with their text", () => {
    const place = (blockId: string, start: number, end: number) => ({ start: { blockId, offset: start }, end: { blockId, offset: end } });
    const marked = (): Editor => {
      const e = new Editor();
      e.doc = { ...e.doc, bookmarks: { price: place("p", 1, 2), other: place("p", 0, 3) } };
      e.edit(del(0, 3));
      expect(e.doc.bookmarks!.price).toMatchObject(place("p", 0, 0));
      return e;
    };
    it("where they were", () => {
      const e = marked();
      e.remote(ins(0, "them "));
      e.undo();
      expect(e.doc.bookmarks).toEqual({ price: place("p", 6, 7), other: place("p", 5, 8) });
    });
    it.each([["deleted", null], ["moved", place("q", 0, 2)]])("but not one that somebody has %s since", (_how, range) => {
      const e = marked();
      e.remote({ type: "setBookmark", name: "price", range });
      e.edit(ins(0, "1", "q")); // the undo of this one passes theirs on
      const theirs = e.doc.bookmarks!.price;
      e.undo();
      e.undo();
      expect(e.text()).toBe("abc|xyz");
      expect(e.doc.bookmarks!.price).toEqual(range ?? undefined);
      expect(e.doc.bookmarks!.other).toEqual(place("p", 0, 3));
      e.redo();
      e.redo();
      expect(e.doc.bookmarks!.price).toEqual(theirs);
    });
  });

  it("leaves a box or a choice as somebody else has set it since", () => {
    const props = (text: string): SdtProps => ({ type: "dropDown", placeholder: false, tag: text });
    const e = new Editor();
    const start = (e.doc = { ...e.doc, sdts: { choice: props("abc") } });
    /** What setSdtContent does. */
    const choose = (text: string): Op[] => {
      const { length } = (e.doc.blocks[0] as Paragraph).runs.map((r) => r.text).join("");
      return [del(0, length), ins(0, text), { type: "setSdtProps", id: "choice", props: props(text) }];
    };
    e.edit(...choose("Red"));
    e.undo();
    e.redo();
    e.remote(...choose("Blue"));
    e.edit(ins(0, "1", "q"));
    e.undo();
    for (const again of [() => e.undo(), () => e.redo(), () => e.undo()]) {
      again();
      expect([e.text().split("|")[0], e.doc.sdts!.choice!.tag]).toEqual(["Blue", "Blue"]);
    }
    // with nobody else there it is put back
    e.doc = start;
    e.edit(...choose("Red"));
    e.undo();
    expect([e.text(), e.doc.sdts!.choice!.tag]).toEqual(["abc|xyz", "abc"]);
  });

  it.each(["R", "Red", "Reddish"])("leaves a choice as somebody else has set it since, and undoes what is behind it in its place: %s", (mine) => {
    const props = (text: string): SdtProps => ({ type: "dropDown", placeholder: false, tag: text });
    const e = new Editor();
    e.doc = { ...e.doc, sdts: { choice: props("abc") } };
    const choose = (before: string, text: string): Op[] => [del(0, before.length), ins(0, text), { type: "setSdtProps", id: "choice", props: props(text) }];
    e.edit(ins(3, " hello world"));
    e.edit(...choose("abc", mine));
    e.remote(...choose(mine, "Blue"));
    const shown = (): string => e.text().split("|")[0]!;
    e.undo();
    expect(shown()).toBe("Blue hello world");
    e.undo();
    expect(shown()).toBe("Blue");
    e.redo();
    expect(shown()).toBe("Blue hello world");
    e.redo();
    expect(shown()).toBe("Blue hello world");
    e.undo();
    e.undo();
    expect([shown(), e.doc.sdts!.choice!.tag]).toEqual(["Blue", "Blue"]);
  });

  it("does nothing to an entry when nobody else edited", () => {
    const ops = [ins(0, "a"), del(0, 1)];
    expect(transformBoth(ops, [], "right")).toEqual([ops, []]);
  });

  it("forgets a comment that the server refused, and passes on what others did since", () => {
    const e = new Editor();
    const comment = (id: string) => {
      const entry = { ops: [], inverseOps: [], reviewOps: [{ type: "removeThread", id } as const], reviewInverses: [], selectionBefore: null, selectionAfter: null, origin: "command" as const, time: (e.time += 5000) };
      e.undoMgr.record(entry);
    };
    e.edit(ins(3, "!"));
    comment("a");
    comment("refused");
    e.remote(ins(0, "them "));
    e.undoMgr.forget({ type: "removeThread", id: "refused" });
    expect(e.undoMgr.popUndo()!.reviewOps).toEqual([{ type: "removeThread", id: "a" }]);
    e.undoMgr.forget({ type: "removeThread", id: "a" }); // undone before the answer came
    expect(e.undoMgr.canRedo).toBe(false);
    e.undo();
    expect(e.text()).toBe("them abc|xyz");
  });
});
