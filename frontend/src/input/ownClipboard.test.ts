// What another tab copied, asked for by the id in its HTML.
import { expect, it, vi } from "vitest";

const tab = async (): Promise<typeof import("./ownClipboard")> => {
  vi.resetModules();
  return import("./ownClipboard");
};

it("comes from the tab that copied it, as long as nothing else was copied there", async () => {
  const [from, to] = [await tab(), await tab()];
  const html = '<meta charset="utf-8"><div data-cw-copy="a-1"><img></div>';
  from.remember({ html, text: "", own: "the picture", id: "a-1" });
  expect(to.copyIn(html)).toBe("a-1");
  expect(await from.recallCopy("a-1")).toBe("the picture");
  expect(await to.recallCopy("a-1")).toBe("the picture");
  from.remember({ html: "<p>text</p>", text: "text", own: "text" });
  expect(from.isLast("a-1")).toBe(false);
  expect(await to.recallCopy("a-1")).toBeNull();
});

it("isn't looked for without an id, or where tabs can't talk", async () => {
  vi.stubGlobal("BroadcastChannel", undefined);
  const { copyIn, recallCopy } = await tab();
  expect(copyIn("<p>data-cw-copy</p>")).toBeUndefined();
  expect(copyIn(null)).toBeUndefined();
  expect(await recallCopy("a-1")).toBeNull();
  vi.unstubAllGlobals();
});
