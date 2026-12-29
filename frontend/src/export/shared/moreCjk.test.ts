// The second CJK font is fetched for whichever editor on the page needs it.
// @vitest-environment node
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { CJK_MORE_FONT_FILE } from "../../fonts/clones";

const fetched: string[] = [];
vi.mock("./bundledFonts", () => ({ loadBundledFont: async (file: string) => (fetched.push(file), new Uint8Array()) }));
vi.mock("../../fonts/cjkMore", () => ({ charactersOf: () => new Set<number>(), lacksCjk: (text: string) => text !== "" }));

beforeEach(() => {
  vi.useFakeTimers();
  vi.resetModules();
  fetched.length = 0;
  vi.stubGlobal("document", { fonts: { add: () => {} } });
  vi.stubGlobal("FontFace", class { load = async (): Promise<void> => {}; });
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

it.each([
  ["is given up with the document of the only editor", 1, false],
  ["is still fetched when another editor opens a document", 2, true],
])("the second CJK font %s", async (_, editors, expected) => {
  const { dropPendingCjk, watchForMoreCjk } = await import("./editorFonts");
  const { cjkText } = await import("../../layout/prepareCache");
  const arrived = vi.fn();
  for (let i = 0; i < editors; i++) watchForMoreCjk(() => arrived());
  cjkText.seen!("\u9f98");
  await vi.advanceTimersByTimeAsync(500);
  dropPendingCjk();
  await vi.advanceTimersByTimeAsync(2000);
  expect(fetched.includes(CJK_MORE_FONT_FILE)).toBe(expected);
  expect(arrived).toHaveBeenCalledTimes(expected ? editors : 0);
});
