import { afterEach, describe, expect, it, vi } from "vitest";

const notices: string[] = [];
vi.mock("../app/notice", () => ({ editorsGone: () => 0, showNotice: (message: string) => notices.push(message) }));

import { lazyDialog, loadDialogsAhead } from "./lazyDialog";

const settled = (): Promise<void> => new Promise((r) => setTimeout(r, 0));

describe("lazyDialog", () => {
  afterEach(() => {
    notices.length = 0;
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("opens once however often it is asked for while loading, and again afterwards", async () => {
    let arrive!: (name: string) => void;
    const open = lazyDialog(() => new Promise<string>((r) => { arrive = r; }));
    const opened: string[] = [];
    open((m) => opened.push(m));
    open((m) => opened.push(`again ${m}`));
    arrive("dialog");
    await settled();
    expect(opened).toEqual(["dialog"]);
    open((m) => opened.push(`later ${m}`));
    arrive("dialog");
    await settled();
    expect(opened).toEqual(["dialog", "later dialog"]);
  });

  it("says when loading fails, and tries again when asked", async () => {
    vi.spyOn(console, "warn").mockImplementation(() => {});
    let tries = 0;
    const open = lazyDialog(() => (++tries === 1 ? Promise.reject(new Error("offline")) : Promise.resolve("dialog")));
    const opened: string[] = [];
    open((m) => opened.push(m));
    await settled();
    expect(opened).toEqual([]);
    expect(notices).toHaveLength(1);
    expect(notices[0]).toMatch(/could not be loaded/);
    open((m) => opened.push(m));
    await settled();
    expect(opened).toEqual(["dialog"]);
    expect(notices).toHaveLength(1);
  });

  it("does not call a dialog that fails to open a failed load", async () => {
    vi.spyOn(console, "warn").mockImplementation(() => {});
    const open = lazyDialog(() => Promise.resolve("dialog"));
    open(() => { throw new Error("broken"); });
    await settled();
    expect(notices).toEqual([]);
  });

  it("fetches the early ones ahead, quietly, and leaves the others", async () => {
    vi.stubGlobal("requestIdleCallback", (run: () => void) => run());
    const early = vi.fn(() => Promise.reject(new Error("offline")));
    const late = vi.fn(() => Promise.resolve("dialog"));
    lazyDialog(early, true);
    lazyDialog(late);
    loadDialogsAhead();
    await settled();
    expect(early).toHaveBeenCalledTimes(1);
    expect(late).not.toHaveBeenCalled();
    expect(notices).toEqual([]);
  });
});
