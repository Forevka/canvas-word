import { afterEach, describe, expect, it, vi } from "vitest";
import { createSurfaceManager, type SurfaceManager } from "./surfaceManager";

// The suite runs without a DOM, so nodes are the few members the manager touches.
interface FakeNode {
  style: { zIndex: string };
  isConnected: boolean;
  contains(n: unknown): boolean;
}
const node = (): FakeNode => {
  const n: FakeNode = { style: { zIndex: "" }, isConnected: true, contains: (o) => o === n };
  return n;
};
const el = (n: FakeNode): HTMLElement => n as unknown as HTMLElement;

const win = new EventTarget();
const fire = (type: string, target: unknown, key?: string): Event => {
  const e = new Event(type, { cancelable: true });
  Object.defineProperty(e, "target", { value: target });
  if (key) Object.defineProperty(e, "key", { value: key });
  win.dispatchEvent(e);
  return e;
};

const focus = vi.fn();
const made: SurfaceManager[] = [];
const editor = (): { root: FakeNode; m: SurfaceManager } => {
  const root = node();
  const m = createSurfaceManager(el(root), focus, win);
  made.push(m);
  return { root, m };
};
const surface = (m: SurfaceManager, kind: "dialog" | "overlay" = "dialog") => {
  const n = node();
  const close = vi.fn(() => h.release());
  const h = m.open({ el: el(n), close, kind });
  return { n, close };
};
const body = node();
const page = { body, activeElement: body };
vi.stubGlobal("document", page);

afterEach(() => {
  for (const m of made.splice(0)) m.dispose();
  page.activeElement = body;
  focus.mockClear();
});

describe("one editor", () => {
  it("gives the keyboard back to the text when a surface closes, unless it is in use elsewhere", () => {
    const { m } = editor();
    const first = surface(m);
    page.activeElement = first.n;
    first.close();
    expect(focus).toHaveBeenCalledOnce();
    const second = surface(m);
    page.activeElement = node(); // something of the host's
    second.close();
    expect(focus).toHaveBeenCalledOnce();
    surface(m);
    page.activeElement = body;
    m.dispose();
    expect(focus).toHaveBeenCalledOnce();
  });

  it("keeps one dialog open at a time and stacks overlays above it", () => {
    const { m } = editor();
    const first = surface(m);
    const second = surface(m);
    const find = surface(m, "overlay");
    expect(first.close).toHaveBeenCalledOnce();
    expect(second.close).not.toHaveBeenCalled();
    expect(Number(find.n.style.zIndex)).toBeGreaterThan(Number(second.n.style.zIndex));
  });

  it("closes only the topmost surface per Escape, wherever focus is", () => {
    const { m } = editor();
    const dialog = surface(m);
    const find = surface(m, "overlay");
    const e = fire("keydown", body, "Escape");
    expect(e.defaultPrevented).toBe(true);
    expect(find.close).toHaveBeenCalledOnce();
    expect(dialog.close).not.toHaveBeenCalled();
  });

  it("leaves Escape to the page when nothing is open", () => {
    editor();
    expect(fire("keydown", body, "Escape").defaultPrevented).toBe(false);
  });

  it("skips a surface whose element was detached without closing", () => {
    const { m } = editor();
    const dialog = surface(m);
    const gone = surface(m, "overlay");
    gone.n.isConnected = false;
    fire("keydown", body, "Escape");
    expect(gone.close).not.toHaveBeenCalled();
    expect(dialog.close).toHaveBeenCalledOnce();
  });
});

describe("two editors on one page (#260)", () => {
  it("a dialog in A survives opening one in B", () => {
    const a = editor();
    const b = editor();
    const inA = surface(a.m);
    surface(b.m);
    expect(inA.close).not.toHaveBeenCalled();
  });

  it("Escape in A does not close B's surface, even if B's opened last", () => {
    const a = editor();
    const b = editor();
    const inA = surface(a.m);
    const inB = surface(b.m);
    fire("keydown", a.root, "Escape");
    expect(inA.close).toHaveBeenCalledOnce();
    expect(inB.close).not.toHaveBeenCalled();
    // A now has nothing open: its Escape must still not reach B.
    expect(fire("keydown", a.root, "Escape").defaultPrevented).toBe(false);
    expect(inB.close).not.toHaveBeenCalled();
  });

  it("one Escape closes one dialog, though closing it leaves the focused element unowned", () => {
    const a = editor();
    const b = editor();
    const inA = surface(a.m);
    const inB = surface(b.m); // opened by a button that kept focus in A's dialog
    fire("keydown", inA.n, "Escape");
    expect(inA.close).toHaveBeenCalledOnce();
    expect(inB.close).not.toHaveBeenCalled();
  });

  it("a key press inside a body-level surface belongs to the editor that opened it", () => {
    const a = editor();
    const b = editor();
    const inA = surface(a.m);
    surface(b.m);
    const e = fire("keydown", inA.n, "k");
    expect([a.m.ownsEvent(e), b.m.ownsEvent(e)]).toEqual([true, false]);
  });

  it("an unowned key press belongs to exactly the last-used editor", () => {
    const a = editor();
    const b = editor();
    fire("pointerdown", a.root);
    let e = fire("keydown", body, "k");
    expect([a.m.ownsEvent(e), b.m.ownsEvent(e)]).toEqual([true, false]);
    fire("focusin", b.root);
    e = fire("keydown", body, "k");
    expect([a.m.ownsEvent(e), b.m.ownsEvent(e)]).toEqual([false, true]);
  });

  it("a key press in a dialog of the page belongs to no editor, unless the editor is in that dialog", () => {
    const a = editor();
    const inDialog = (dialog: unknown): Event => fire("keydown", { closest: () => dialog }, "f");
    expect(a.m.ownsEvent(inDialog(node()))).toBe(false);
    expect(a.m.ownsEvent(inDialog(a.root))).toBe(true); // the fake node contains itself
    expect(a.m.ownsEvent(inDialog(null))).toBe(true);
  });

  it("dispose closes its own surfaces, stops listening, and hands ownership over", () => {
    const a = editor();
    const b = editor();
    const inA = surface(a.m);
    const inB = surface(b.m);
    b.m.dispose();
    expect(inB.close).toHaveBeenCalledOnce();
    expect(inA.close).not.toHaveBeenCalled();
    fire("keydown", body, "Escape");
    expect(inA.close).toHaveBeenCalledOnce();
    expect(inB.close).toHaveBeenCalledOnce();
  });
});
