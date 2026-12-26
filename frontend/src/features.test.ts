import { describe, expect, it, vi } from "vitest";
import { createFeatures } from "./features";
import type { MenuEntry } from "./ui/contextMenu";

const item = (label: string, feature?: "captions" | "compare"): MenuEntry => ({ kind: "item", label, onClick: () => {}, ...(feature ? { feature } : {}) });
const sep: MenuEntry = { kind: "sep" };
const shown = (entries: MenuEntry[]): string[] => entries.map((e) => (e.kind === "sep" ? "-" : e.kind === "submenu" ? `${e.label}(${shown(e.items)})` : e.label));

describe("what a host leaves out", () => {
  it("is nothing, unless it says so", () => {
    expect(createFeatures().on("captions")).toBe(true);
    expect(createFeatures({ captions: true }).on("compare")).toBe(true);
    expect(createFeatures({ captions: false }).on("captions")).toBe(false);
  });

  it("is not in menus, and leaves no lines or empty submenus behind", () => {
    const entries: MenuEntry[] = [
      item("Cut"), sep, item("Caption", "captions"), sep, item("Table"),
      { kind: "submenu", label: "More", items: [item("List", "captions"), item("Compare", "compare")] },
      sep, { kind: "submenu", label: "Only", items: [item("Reference", "captions")] },
    ];
    expect(shown(createFeatures().menu(entries))).toEqual(["Cut", "-", "Caption", "-", "Table", "More(List,Compare)", "-", "Only(Reference)"]);
    expect(shown(createFeatures({ captions: false }).menu(entries))).toEqual(["Cut", "-", "Table", "More(Compare)"]);
  });

  it("can change later, and only what the last call says counts", () => {
    const f = createFeatures({ captions: false });
    f.set({ compare: false });
    expect([f.on("captions"), f.on("compare")]).toEqual([true, false]);
  });
});

describe("telling the host what was used", () => {
  it("happens once for each feature", () => {
    const told = vi.fn();
    const f = createFeatures({}, told);
    f.used("captions");
    f.used("compare");
    f.used("captions");
    expect(told.mock.calls).toEqual([["captions"], ["compare"]]);
  });

  it("doesn't happen when nothing came of it", () => {
    const told = vi.fn();
    const f = createFeatures({}, told);
    let doc = {};
    f.using("captions", () => doc, () => {});
    expect(told).not.toHaveBeenCalled();
    f.using("captions", () => doc, () => { doc = {}; });
    expect(told).toHaveBeenCalledOnce();
  });

  it("goes on when the host's function throws", () => {
    const log = vi.spyOn(console, "error").mockImplementation(() => {});
    const f = createFeatures({}, () => { throw new Error("theirs"); });
    expect(() => f.used("compare")).not.toThrow();
    expect(log).toHaveBeenCalledOnce();
    log.mockRestore();
  });
});
